#Requires -Version 5.1
<#
.SYNOPSIS
    Installs the Pharmacy Tools Excel Add-In (NADAC Lookup) v2.3.6

.DESCRIPTION
    Builds an Excel .xlam add-in containing:
      - modNADAC          : NADAC Lookup main module (v2.3.6)
      - frmDatasetManager : Full Dataset Manager UserForm (v2.3.6)
    Then injects a custom ribbon tab and pharmacy-bottle icon.
    Registers the add-in so it loads automatically in Excel.

    v2.3.6 (2026-04-09):
      - Critical fix: sort parameter in POST body changed from "sort"
        (singular, silently ignored by the API) to "sorts" (plural,
        the correct DKAN query API key). The wrong key caused the API
        to return records in default insertion order (oldest first),
        so BestRecord() always found the oldest rate (2024-12-18)
        instead of the most recent one (2026-04-08). This was the
        root cause of stale effective dates despite correct data
        existing in the 2026 dataset.
      - Added verbose diagnostic logging: POST URL, date ceiling,
        first effective_date from raw response, record count per
        batch, and response previews on empty/unexpected results.

    v2.3.5 (2026-04-09):
      - Fix: POST now uses dataset-ID/index endpoint
        (POST /api/1/datastore/query/{datasetID}/0) instead of the
        distribution UUID endpoint. Distribution UUIDs rotate on every
        weekly dataset refresh, causing stale-UUID 400 errors that silently
        fell back to cached/old data. The indexed endpoint is stable and
        requires no UUID resolution at all.
      - Fix: distribution UUID resolution is now deferred to a fallback path
        only triggered on 400, eliminating the pre-batch metastore round-trip.
      - Fix: FetchDistUUID JSON parser now handles both the show-reference-ids
        expanded-object format and the plain %Ref: reference format, and is
        tolerant of whitespace in the response.
      - Fix: NADAC Calculations now inserts the three output columns
        immediately after NADAC Effective Date (before Retail) rather than
        appending them at the end of the sheet. Source columns that shift
        right due to the insertion are automatically adjusted.

    v2.3.4 (2026-04-09):
      - New tool: NADAC Calculations — adds NADAC Based Cost,
        NADAC Calculated Margin, and Actual Cost columns after a
        NADAC Lookup run. Available as a ribbon button in the
        Pharmacy Tools > NADAC group.

    v2.3.3 (2026-04-09):
      - Fix: m_LastHttpStatus moved to module-level declarations
        (was incorrectly placed inside HttpPost function body)

    v2.3.2 (2026-04-09):
      - Distribution UUID auto-discovered from CMS metastore at runtime.
        Hardcoded UUIDs now serve only as a fast-path fallback; stale UUIDs
        no longer cause 400 errors.
      - POST 400 auto-retry: on a 400 response the add-in re-queries the
        metastore for a fresh UUID and retries the batch once before
        falling back to GET.

    v2.3.1 hotfix (2026-04-09):
      - 2026 dataset and distribution UUIDs hardcoded (POST now works for 2026)

    v2.3 changes vs v2.2:
      - Dataset Manager replaced with a proper UserForm grid showing
        all built-in and custom years with Edit / Delete / Reset
      - Re-run colour reset: all rows cleared to white before each run;
        salmon-red re-applied only to current-run failures
      - About screen updated

.NOTES
    Run as the end user (not as Administrator).
    Excel must be installed.  PowerShell 5.1+.
#>

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

Write-Host ''
Write-Host '  =====================================================' -ForegroundColor Cyan
Write-Host '   Pharmacy Tools Add-In  --  Installer  v2.3.6'        -ForegroundColor Cyan
Write-Host '  =====================================================' -ForegroundColor Cyan
Write-Host ''

# -----------------------------------------------------------------------------
#  PRE-FLIGHT
# -----------------------------------------------------------------------------
$RegVBOM = 'HKCU:\Software\Microsoft\Office'
$OfficeVersions = Get-ChildItem $RegVBOM -ErrorAction SilentlyContinue |
    Where-Object { $_.PSChildName -match '^\d+\.\d+$' } |
    Sort-Object { [double]$_.PSChildName } -Descending

if (-not $OfficeVersions) {
    Write-Host '  ERROR: Microsoft Office registry keys not found.' -ForegroundColor Red
    Write-Host '  Please ensure Excel is installed before running this script.' -ForegroundColor Red
    exit 1
}

$OfficeVer  = $OfficeVersions[0].PSChildName
$VBOMPath   = "$RegVBOM\$OfficeVer\Excel\Security"
$VBOMName   = 'AccessVBOM'

Write-Host "  Detected Office version : $OfficeVer" -ForegroundColor DarkGray

# Check for running Excel instances
$xlProcs = Get-Process -Name EXCEL -ErrorAction SilentlyContinue
if ($xlProcs) {
    Write-Host ''
    Write-Host '  WARNING: Excel is currently open.' -ForegroundColor Yellow
    Write-Host '  Please save your work and close Excel, then press Enter to continue.'
    Read-Host '  Press Enter when Excel is closed'
    $xlProcs = Get-Process -Name EXCEL -ErrorAction SilentlyContinue
    if ($xlProcs) {
        Write-Host '  Excel is still running. Proceeding anyway -- the add-in may not load' -ForegroundColor Yellow
        Write-Host '  correctly until Excel is restarted.' -ForegroundColor Yellow
    }
}

# Enable AccessVBOM (trust VBA project object model)
$OldVBOM = $null
try {
    $OldVBOM = (Get-ItemProperty -Path $VBOMPath -Name $VBOMName -ErrorAction Stop).$VBOMName
} catch { $OldVBOM = $null }
Set-ItemProperty -Path $VBOMPath -Name $VBOMName -Value 1 -Type DWord -Force
Write-Host "  AccessVBOM enabled for Office $OfficeVer" -ForegroundColor DarkGray

# Install path
$AddinDir  = Join-Path $env:APPDATA 'PharmacyTools'
$AddinPath = Join-Path $AddinDir    'NADACLookup.xlam'
if (-not (Test-Path $AddinDir)) { New-Item -ItemType Directory -Path $AddinDir -Force | Out-Null }

# -----------------------------------------------------------------------------
#  SOURCE ASSETS
# -----------------------------------------------------------------------------
$IconB64 = 'iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAABV0lEQVR4nM1XMQ7CMAxMKv6RkQ906wMYkPITlg5IHZgYKjGw8JNKDDygWz/QsS8pA2oVJXZquylwEyTO+eI4rqMVA8ZWI8VuaGpN5SQZUh1LhEQNpI45QtCJmHOMULKGTMQ5Vw5HtoVzbA3ErWMGEscQYrwZxWgtfC7X105CKEk2DKCyGImx1Xi/nVDC8vwg35KhqXXmD6QMvQ+Im30EQ1PrUilRjUgiYMI+L4Kxvmuja6DcCerAEpbKMzbv7376z4qAsdW4zwvVdy26209k4HBDYkRHAIWfCl9YIABLFgivy3H+fbg+2c6V8nIg1eeXgzkCHOfuzv0xSiRcZJDzb0YiuIZbVkII4C1YEjGFmZuEEEgNSSoYW40+v3Yn3Qmso6HUgL5roz2Ay88uxakxC1hSvAax6JIaR3cBRdhkT2lwf96W/+fDhELIgehplkLI6sepVAgnX95X9Nb4jUrLGgAAAABJRU5ErkJggg=='

$Icon2B64 = 'iVBORw0KGgoAAAANSUhEUgAAACAAAAAgCAYAAABzenr0AAABtklEQVR4nO1XLWzCQBT+uqCakIWEBIGsmZw702XBFFHDBLglKAR6FoWdnpgimQMxTAUYQsDUITF1m1hG0pAmtSC2V9rrtYxxZRN8yaU/73vvfXf33iUH/DEU/odmsk2WCR3LjuQMPjSTba5ur49O4L59pto/nPeIkBwZKPlyugjIvu9BVfNHiwqjpJVJhA5gngN2y76cLvDaewEAVBu1QMSoP5Qm4K55j5JWBkw2cyxbyYlI1UYNo/4w9twHEs0jxVcXCjggwK94YVwkBaLZJM1KFoIV4Kv3RFuA1Bo4FJltgcwu4KEAX21Y0soAdgcFkN05QHkcy76JbQERToWYAG/lCon5YkE6JybAW7l47HSFjg/dDvLFgjQOQViEANBst9Bst5LM0jiJJ2Hv6Tk1sCxOrAtOVQOJXcAXyb5Ex3CAcxecu+DcBf+gCyJF6K1cMEOHv/bBDD0yKCDPCXNFHBo8J3EFCJPBGABQqRtCe6VuYDIYJ9rTfGMCHMtWYLKNeqn+2JmSp4mgSfDxqAAB7moGAGERYciqAX/tAwAJmPOXU10z2UzoKQk082/EBARCshQBYE4vWyOKN1nNdj3pAAAAAElFTkSuQmCC'

$VbaCode = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'vba/NADACAddin.bas'))
$RibbonXml = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'ribbon/customUI14.xml'))

# -----------------------------------------------------------------------------
#  STEP 1  --  Build XLAM via Excel COM
# -----------------------------------------------------------------------------
Write-Host '  Step 1/3 : Building XLAM ...' -ForegroundColor White

$Xl  = $null
$Wb  = $null
try {
    $Xl = New-Object -ComObject Excel.Application
    $Xl.Visible              = $false
    $Xl.DisplayAlerts        = $false
    $Xl.AutomationSecurity   = 1        # msoAutomationSecurityLow

    $Wb = $Xl.Workbooks.Add()

    # -- Main VBA module -------------------------------------------------------
    $Mod = $Wb.VBProject.VBComponents.Add(1)    # 1 = vbext_ct_StdModule
    $Mod.Name = 'modNADAC'
    $Mod.CodeModule.AddFromString($VbaCode)
    Write-Host '    modNADAC added.' -ForegroundColor DarkGray

    # No UserForm -- Dataset Manager uses MsgBox/InputBox in modNADAC

    # -- Save as XLAM ----------------------------------------------------------
    $TmpPath = Join-Path $env:TEMP 'NADACLookup_tmp.xlam'
    if (Test-Path $TmpPath) { Remove-Item $TmpPath -Force }
    $Wb.SaveAs($TmpPath, 55)    # 55 = xlOpenXMLAddIn (.xlam)
    Write-Host '    Saved to temp XLAM.' -ForegroundColor DarkGray

} finally {
    if ($Wb)  { try { $Wb.Close($false) }  catch {} }
    if ($Xl)  { try { $Xl.Quit() }         catch {} }
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($Xl) | Out-Null
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}
Write-Host '  Step 1/3 : XLAM built.' -ForegroundColor Green


# -----------------------------------------------------------------------------
#  STEP 2  --  Inject ribbon XML and icon into XLAM zip
# -----------------------------------------------------------------------------
Write-Host '  Step 2/3 : Injecting ribbon and icon ...' -ForegroundColor White

Add-Type -AssemblyName System.IO.Compression.FileSystem

$ZipPath = $TmpPath + '.zip'
Copy-Item $TmpPath $ZipPath -Force

$Zip = [System.IO.Compression.ZipFile]::Open($ZipPath, 'Update')

# Helper: remove existing entry if present
function Remove-ZipEntry($zip, $entryName) {
    $existing = $zip.Entries | Where-Object { $_.FullName -eq $entryName }
    if ($existing) { $existing.Delete() }
}

# -- customUI/customUI14.xml ---------------------------------------------------
Remove-ZipEntry $Zip 'customUI/customUI14.xml'
$cuEntry = $Zip.CreateEntry('customUI/customUI14.xml')
$sw = [System.IO.StreamWriter]::new($cuEntry.Open(), [System.Text.Encoding]::UTF8)
$sw.Write($RibbonXml)
$sw.Close()

# -- image injected above into customUI/images/ -----------------------------
# -- customUI/images/image1.png  (pharmacy bottle icon) ----------------------
Remove-ZipEntry $Zip 'customUI/images/image1.png'
$imgBytes = [Convert]::FromBase64String($IconB64)
$imgEntry = $Zip.CreateEntry('customUI/images/image1.png')
$imgStream = $imgEntry.Open()
$imgStream.Write($imgBytes, 0, $imgBytes.Length)
$imgStream.Close()

# -- customUI/images/image2.png  (calculator / NADAC Calculations icon) ------
Remove-ZipEntry $Zip 'customUI/images/image2.png'
$img2Bytes = [Convert]::FromBase64String($Icon2B64)
$img2Entry = $Zip.CreateEntry('customUI/images/image2.png')
$img2Stream = $img2Entry.Open()
$img2Stream.Write($img2Bytes, 0, $img2Bytes.Length)
$img2Stream.Close()

# -- customUI/_rels/customUI14.xml.rels  (image relationship) -----------------
Remove-ZipEntry $Zip 'customUI/_rels/customUI14.xml.rels'
$cuRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="images/image1.png"/><Relationship Id="rIdImg2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="images/image2.png"/></Relationships>'
$cuRelsE = $Zip.CreateEntry('customUI/_rels/customUI14.xml.rels')
$swCR = [System.IO.StreamWriter]::new($cuRelsE.Open(), [System.Text.Encoding]::UTF8)
$swCR.Write($cuRels)
$swCR.Close()

# -- _rels/.rels  (add customUI relationship) ----------------------------------
$relsEntry = $Zip.Entries | Where-Object { $_.FullName -eq '_rels/.rels' }
$relsXml   = ''
if ($relsEntry) {
    $sr      = [System.IO.StreamReader]::new($relsEntry.Open())
    $relsXml = $sr.ReadToEnd()
    $sr.Close()
    $relsEntry.Delete()
}
if ($relsXml -eq '') {
    $relsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
}
# Remove any stale customUI relationship
$relsXml = $relsXml -replace '<Relationship[^/]*/>\s*(?=<)', {
    $m = $args[0].Value
    if ($m -match 'customUI') { '' } else { $m }
}
$relsXml = $relsXml -replace '(<Relationship[^>]*customUI[^>]*/>\s*)', ''
# Inject fresh one before </Relationships>
$cuRel = '<Relationship Id="rId100" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="customUI/customUI14.xml"/>'
$relsXml = $relsXml -replace '</Relationships>', "$cuRel</Relationships>"

$newRels = $Zip.CreateEntry('_rels/.rels')
$sw2 = [System.IO.StreamWriter]::new($newRels.Open(), [System.Text.Encoding]::UTF8)
$sw2.Write($relsXml)
$sw2.Close()

# (no workbook.xml.rels image entry needed -- icon is in customUI/images/)

# -- [Content_Types].xml  (register customUI and png types) --------------------
$ctEntry = $Zip.Entries | Where-Object { $_.FullName -eq '[Content_Types].xml' }
$ctXml   = ''
if ($ctEntry) {
    $sr5  = [System.IO.StreamReader]::new($ctEntry.Open())
    $ctXml = $sr5.ReadToEnd()
    $sr5.Close()
    $ctEntry.Delete()
}
if ($ctXml -notmatch 'customUI14\.xml') {
    $cuType = '<Override PartName="/customUI/customUI14.xml" ContentType="application/xml"/>'
    $ctXml  = $ctXml -replace '</Types>', "$cuType</Types>"
}
if ($ctXml -notmatch 'Extension="png"') {
    $pngType = '<Default Extension="png" ContentType="image/png"/>'
    $ctXml   = $ctXml -replace '</Types>', "$pngType</Types>"
}
$newCt = $Zip.CreateEntry('[Content_Types].xml')
$sw6 = [System.IO.StreamWriter]::new($newCt.Open(), [System.Text.Encoding]::UTF8)
$sw6.Write($ctXml)
$sw6.Close()

$Zip.Dispose()

# Rename back to .xlam and move to install dir
if (Test-Path $AddinPath) { Remove-Item $AddinPath -Force }
Move-Item $ZipPath $AddinPath -Force
if (Test-Path $TmpPath) { Remove-Item $TmpPath -Force }

Write-Host '  Step 2/3 : Ribbon and icon injected.' -ForegroundColor Green


# -----------------------------------------------------------------------------
#  STEP 3  --  Register add-in via Excel registry (OPEN key)
# -----------------------------------------------------------------------------
Write-Host '  Step 3/3 : Registering add-in ...' -ForegroundColor White

$XlAddinsKey = "HKCU:\Software\Microsoft\Office\$OfficeVer\Excel\Add-in Manager"
if (-not (Test-Path $XlAddinsKey)) {
    New-Item -Path $XlAddinsKey -Force | Out-Null
}
Set-ItemProperty -Path $XlAddinsKey -Name $AddinPath -Value '' -Type String -Force

# Write the OPEN key so Excel loads it automatically
$OpenKey = "HKCU:\Software\Microsoft\Office\$OfficeVer\Excel\Options"
if (-not (Test-Path $OpenKey)) {
    New-Item -Path $OpenKey -Force | Out-Null
}
# Find or assign an OPEN slot (OPEN, OPEN1, OPEN2, ...)
$OpenProps  = Get-ItemProperty -Path $OpenKey -ErrorAction SilentlyContinue
$ExistSlot  = $null
$NextSlot   = 'OPEN'
$slotNum    = 0
do {
    $slotName = if ($slotNum -eq 0) { 'OPEN' } else { "OPEN$slotNum" }
    $slotProperty = $OpenProps.PSObject.Properties[$slotName]
    $slotVal  = if ($slotProperty) { $slotProperty.Value } else { $null }
    if ($slotVal -eq $null) {
        if ($ExistSlot -eq $null) { $NextSlot = $slotName }
        break
    }
    if ($slotVal -like "*NADACLookup.xlam*") {
        $ExistSlot = $slotName
        break
    }
    $slotNum++
} while ($slotNum -le 20)

$RegSlot = if ($ExistSlot) { $ExistSlot } else { $NextSlot }
Set-ItemProperty -Path $OpenKey -Name $RegSlot -Value "/R `"$AddinPath`"" -Type String -Force
Write-Host "    Registered in OPEN slot: $RegSlot" -ForegroundColor DarkGray

Write-Host '  Step 3/3 : Add-in registered.' -ForegroundColor Green


# -----------------------------------------------------------------------------
#  RESTORE AccessVBOM
# -----------------------------------------------------------------------------
try {
    if ($OldVBOM -ne $null) {
        Set-ItemProperty -Path $VBOMPath -Name $VBOMName -Value $OldVBOM -Type DWord -Force
    } else {
        Remove-ItemProperty -Path $VBOMPath -Name $VBOMName -ErrorAction SilentlyContinue
    }
} catch {}

# -----------------------------------------------------------------------------
#  DONE
# -----------------------------------------------------------------------------
Write-Host ''
Write-Host '  =====================================================' -ForegroundColor Green
Write-Host '   Pharmacy Tools Add-In installed successfully!'        -ForegroundColor Green
Write-Host '   Version 2.3.6'                                        -ForegroundColor Green
Write-Host '  =====================================================' -ForegroundColor Green
Write-Host ''
Write-Host '  What is new in v2.3.6:' -ForegroundColor White
Write-Host '    - Critical fix: NADAC rates now return current 2026 dates.'
Write-Host '      Root cause: POST body used "sort" (singular) which the'
Write-Host '      DKAN API silently ignores. Changed to "sorts" (plural).'
Write-Host '      Records now return in effective_date DESC order so the'
Write-Host '      most recent rate is matched, not the oldest.'
Write-Host '    - Verbose diagnostic logging added to lookup log file.'
Write-Host ''
Write-Host '  Next steps:' -ForegroundColor White
Write-Host '    1. Open Excel'
Write-Host '    2. Open your pharmacy spreadsheet'
Write-Host '    3. Click the  Pharmacy Tools  tab in the ribbon'
Write-Host '    4. Click  NADAC Lookup  to price your rows'
Write-Host '    5. Click  Manage Datasets  to view or edit dataset config'
Write-Host ''
Write-Host '  Add-in installed to:' -ForegroundColor DarkGray
Write-Host "    $AddinPath"          -ForegroundColor DarkGray
Write-Host ''
Write-Host '  To uninstall:' -ForegroundColor DarkGray
Write-Host '    Excel > File > Options > Add-ins > Manage: Excel Add-ins > Go' -ForegroundColor DarkGray
Write-Host "    Uncheck NADACLookup, then delete: $AddinPath" -ForegroundColor DarkGray
Write-Host ''