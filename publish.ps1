<#
.SYNOPSIS
    Publishes the Excel add-ins from this repository to the SharePoint folder that users install from.

.DESCRIPTION
    Users never touch this repository. INSTALL_excel_addins.bat and each add-in's versionCheck module
    download from the excel_addins folder in OneDrive (SharePoint). This script copies the release files
    there, and OneDrive syncs them to SharePoint:

        <add-in folder>\<add-in>.xlam
        <add-in folder>\README.md
        README.md
        INSTALL_excel_addins.bat
        <add-in folder>\version.txt

    version.txt files are copied last, so the Info window only reports an update once the new .xlam
    and installer are in place. Files that have not changed are skipped.

    The add-ins are read from the ADDIN_<n>_FOLDER / ADDIN_<n>_FILE lines in INSTALL_excel_addins.bat.

    Every add-in is checked before anything is copied. If a check fails, nothing is published:
      - the .xlam, version.txt and macros\versionCheck.bas exist
      - version.txt matches LOCAL_VERSION in macros\versionCheck.bas
    These checks can be overridden with -Force:
      - the macros were exported after the .xlam was last saved
      - the files to publish are committed in git
      - the version is not lower than the one already published

.PARAMETER AddIn
    Folder names of the add-ins to publish, e.g. report_compiler_excel_addin. Default: all of them.
    The installer and the top README are always published when they have changed.

.PARAMETER Destination
    The published excel_addins folder. Default:
    %OneDriveCommercial%\Personal\Schou-Codes-and-Files\excel_addins

.PARAMETER Force
    Publish even if checks that -Force can override fail (see the description).

.EXAMPLE
    .\publish.ps1 -WhatIf
    Shows what would be copied, without copying anything.

.EXAMPLE
    .\publish.ps1 report_compiler_excel_addin
    Publishes only the Report Compiler (plus the installer and top README, if they changed).
#>
[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [Parameter(Position = 0)]
    [string[]]$AddIn,
    [string]$Destination,
    [switch]$Force
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

$repo = $PSScriptRoot.TrimEnd('\')
$installerName = 'INSTALL_excel_addins.bat'

# ---- Destination ----------------------------------------------------------------------------------------------

if (-not $Destination) {
    if (-not $env:OneDriveCommercial) {
        throw 'OneDrive for Business was not found on this PC. Give the excel_addins folder with -Destination.'
    }
    $Destination = Join-Path $env:OneDriveCommercial 'Personal\Schou-Codes-and-Files\excel_addins'
}
if (-not (Test-Path -LiteralPath $Destination -PathType Container)) {
    throw "The folder '$Destination' does not exist. Give the published excel_addins folder with -Destination."
}
$Destination = (Resolve-Path -LiteralPath $Destination).ProviderPath.TrimEnd('\')
if ($Destination -ieq $repo -or $Destination.StartsWith("$repo\", [StringComparison]::OrdinalIgnoreCase)) {
    throw "The destination '$Destination' is inside this repository. Give the OneDrive excel_addins folder with -Destination."
}

# ---- Add-ins, as listed in the installer ----------------------------------------------------------------------

$fields = @{}
foreach ($line in Get-Content -LiteralPath (Join-Path $repo $installerName)) {
    if ($line -match '^\s*SET\s+"ADDIN_(\d+)_(FOLDER|FILE)=(.*)"\s*$') {
        $n = [int]$Matches[1]
        if (-not $fields.ContainsKey($n)) { $fields[$n] = @{} }
        $fields[$n][$Matches[2]] = $Matches[3]
    }
}
$all = @(foreach ($n in ($fields.Keys | Sort-Object)) {
    if (-not $fields[$n]['FOLDER'] -or -not $fields[$n]['FILE']) {
        throw "ADDIN_$n in $installerName needs both a FOLDER and a FILE line."
    }
    [pscustomobject]@{ Folder = $fields[$n]['FOLDER']; File = $fields[$n]['FILE'] }
})
if (-not $all) { throw "No ADDIN_<n>_FOLDER / ADDIN_<n>_FILE lines found in $installerName." }

if ($AddIn) {
    $unknown = @($AddIn | Where-Object { $all.Folder -notcontains $_ })
    if ($unknown) {
        throw "Not in the installer: $($unknown -join ', '). The add-ins are: $($all.Folder -join ', ')"
    }
    $selected = @($all | Where-Object { $AddIn -contains $_.Folder })
} else {
    $selected = $all
}

# ---- Helpers --------------------------------------------------------------------------------------------------

function Invoke-Git {
    # Windows PowerShell turns native stderr into errors, so don't let git's messages stop the script.
    $ErrorActionPreference = 'Continue'
    if (-not (Get-Command git -ErrorAction SilentlyContinue)) { return $null }
    $output = & git -C $repo @args 2>$null
    if ($LASTEXITCODE -ne 0) { return $null }
    return ,@($output)
}

function Compare-Version([string]$a, [string]$b) {
    try { return ([version]$a).CompareTo([version]$b) } catch { return $null }
}

function Get-Hash([string]$path) {
    # Not Get-FileHash: in Windows PowerShell it returns nothing when the script runs with -WhatIf
    $sha = [System.Security.Cryptography.SHA256]::Create()
    $stream = [System.IO.File]::OpenRead($path)
    try { return [BitConverter]::ToString($sha.ComputeHash($stream)) }
    finally { $stream.Dispose(); $sha.Dispose() }
}

# ---- Checks ---------------------------------------------------------------------------------------------------

$errors   = New-Object System.Collections.Generic.List[string]   # always stop the publish
$blockers = New-Object System.Collections.Generic.List[string]   # stop the publish unless -Force
$warnings = New-Object System.Collections.Generic.List[string]

$addinFiles   = New-Object System.Collections.Generic.List[string]   # relative paths, copied first
$versionFiles = New-Object System.Collections.Generic.List[string]   # copied last
$summary      = New-Object System.Collections.Generic.List[string]

foreach ($a in $selected) {
    $dir = Join-Path $repo $a.Folder
    $xlam = Join-Path $dir $a.File
    $versionFile = Join-Path $dir 'version.txt'
    $versionCheck = Join-Path $dir 'macros\versionCheck.bas'

    $missing = @($xlam, $versionFile, $versionCheck | Where-Object { -not (Test-Path -LiteralPath $_) })
    if ($missing) {
        foreach ($m in $missing) { $errors.Add("$($a.Folder): $($m.Substring($dir.Length + 1)) is missing") }
        continue
    }

    $version = (Get-Content -LiteralPath $versionFile -Raw).Trim()
    if ($null -eq (Compare-Version $version $version)) {
        $errors.Add("$($a.Folder): version.txt holds '$version', which is not a version number like 1.2.3")
        continue
    }

    $match = Select-String -LiteralPath $versionCheck -Pattern 'LOCAL_VERSION\s+As\s+String\s*=\s*"([^"]*)"' |
        Select-Object -First 1
    if (-not $match) {
        $errors.Add("$($a.Folder): no LOCAL_VERSION constant found in macros\versionCheck.bas")
        continue
    }
    $localVersion = $match.Matches[0].Groups[1].Value
    if ($localVersion -ne $version) {
        $errors.Add("$($a.Folder): version.txt says $version, but LOCAL_VERSION in the add-in is $localVersion. " +
            'Set both to the same number, save the add-in and run export_macros.py.')
    }

    # The LOCAL_VERSION check above reads the exported macros, so they must be newer than the .xlam.
    $newestMacro = Get-ChildItem -LiteralPath (Join-Path $dir 'macros') -File |
        Sort-Object LastWriteTime | Select-Object -Last 1
    if ((Get-Item -LiteralPath $xlam).LastWriteTime -gt $newestMacro.LastWriteTime.AddMinutes(1)) {
        $blockers.Add("$($a.Folder): $($a.File) was saved after its macros were last exported. " +
            "Run: python export_macros.py $($a.Folder)")
    }

    # Compare with what users currently get.
    $publishedVersionFile = Join-Path $Destination "$($a.Folder)\version.txt"
    $publishedXlam = Join-Path $Destination "$($a.Folder)\$($a.File)"
    $publishedVersion = $null
    if (Test-Path -LiteralPath $publishedVersionFile) {
        $publishedVersion = (Get-Content -LiteralPath $publishedVersionFile -Raw).Trim()
        $cmp = Compare-Version $version $publishedVersion
        if ($cmp -lt 0) {
            $blockers.Add("$($a.Folder): version $version is lower than the published version $publishedVersion")
        } elseif ($cmp -eq 0 -and (Test-Path -LiteralPath $publishedXlam) -and
                  (Get-Hash $xlam) -ne (Get-Hash $publishedXlam)) {
            $warnings.Add("$($a.Folder): $($a.File) has changed but its version is still $version, " +
                'so users are not told about the update')
        }
    }
    $summary.Add(('{0,-38} {1,-10} -> {2}' -f $a.Folder, $(if ($publishedVersion) { $publishedVersion } else { '(new)' }), $version))

    $addinFiles.Add("$($a.Folder)\$($a.File)")
    if (Test-Path -LiteralPath (Join-Path $dir 'README.md')) { $addinFiles.Add("$($a.Folder)\README.md") }
    $versionFiles.Add("$($a.Folder)\version.txt")
}

$sharedFiles = @('README.md', $installerName) | Where-Object { Test-Path -LiteralPath (Join-Path $repo $_) }
$toPublish = @($addinFiles) + @($sharedFiles) + @($versionFiles)

# Publish only what is in git, so SharePoint always matches a commit.
$status = Invoke-Git status --porcelain -- @($toPublish | ForEach-Object { $_ -replace '\\', '/' })
if ($null -eq $status) {
    $warnings.Add('Could not ask git whether the files are committed (git not installed, or this is not a git clone)')
} elseif ($status.Count -gt 0) {
    $blockers.Add("These files have changes that are not committed:`n      " + ($status -join "`n      "))
} else {
    $ahead = Invoke-Git rev-list --count '@{u}..HEAD'
    if ($ahead -and [int]$ahead[0] -gt 0) {
        $warnings.Add("$($ahead[0]) commit(s) are not pushed to GitHub yet")
    }
}

# ---- Report ---------------------------------------------------------------------------------------------------

Write-Host "Publishing to $Destination`n"
if ($summary.Count) {
    Write-Host ('{0,-38} {1,-10}    {2}' -f 'Add-in', 'Published', 'This repo')
    $summary | ForEach-Object { Write-Host $_ }
    Write-Host ''
}
foreach ($w in $warnings) { Write-Warning $w }

if ($errors.Count -or ($blockers.Count -and -not $Force)) {
    foreach ($e in $errors) { Write-Host "ERROR: $e" -ForegroundColor Red }
    foreach ($b in $blockers) { Write-Host "ERROR: $b" -ForegroundColor Red }
    if ($blockers.Count -and -not $errors.Count) {
        Write-Host 'Use -Force to publish anyway.' -ForegroundColor Yellow
    }
    Write-Host 'Nothing was published.' -ForegroundColor Red
    exit 1
}
foreach ($b in $blockers) { Write-Warning "$b (published anyway because of -Force)" }

# ---- Copy -----------------------------------------------------------------------------------------------------

$copied = 0
$unchanged = 0
foreach ($rel in $toPublish) {
    $src = Join-Path $repo $rel
    $dst = Join-Path $Destination $rel
    if ((Test-Path -LiteralPath $dst) -and (Get-Hash $src) -eq (Get-Hash $dst)) {
        $unchanged++
        continue
    }
    if ($PSCmdlet.ShouldProcess($dst, "Copy $rel")) {
        $dstDir = Split-Path -Parent $dst
        if (-not (Test-Path -LiteralPath $dstDir)) { New-Item -ItemType Directory -Path $dstDir | Out-Null }
        Copy-Item -LiteralPath $src -Destination $dst -Force
        Write-Host "  copied     $rel"
        $copied++
    }
}

if ($WhatIfPreference) {
    Write-Host "`nNothing was copied (-WhatIf). $unchanged file(s) are already up to date."
} else {
    Write-Host "`nDone: $copied file(s) copied, $unchanged already up to date."
    if ($copied) { Write-Host 'OneDrive now syncs them to SharePoint. Check that the OneDrive icon shows it is up to date.' }
}
