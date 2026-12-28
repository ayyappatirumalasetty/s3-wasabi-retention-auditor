<#
.SYNOPSIS
    Vendor-neutral, read-only per-version Object Lock & retention auditor for S3 / Wasabi buckets.
    The heavy lifting (parallel listing, per-version retention, cohort analysis, all totals) is done by a small
    embedded Python collector (boto3 + SQLite, low memory, resumable SQLite checkpoint); PowerShell checks the
    prerequisites and builds the formatted Excel workbook from the collector's summary.

    The result is ONE Excel workbook (nothing is printed to the console except progress):
        Dashboard         - key numbers, plain-English findings, charts (storage only - no cost figures)
        Retention Cohorts - versions grouped by write date, lock mode, and expiry date (vendor-neutral, charts)
        Expiry Timeline   - when deleted/locked data becomes free to purge (charts)
        Top Folders       - which folder prefixes hold the most data and % reclaimable (chart)
        Cost Estimate     - OPTIONAL separate sheet with an editable price (omit with -NoCostSheet)
        Guide & Glossary  - what every term means
        Detail Data       - one row per version (filter / search)

.PREREQUISITES (run once in PowerShell 7)
    The script CHECKS everything itself before it starts (PowerShell 7, AWS.Tools.Common, AWS.Tools.S3,
    ImportExcel, output folder, network path to Wasabi, credential profile, bucket access). Anything missing is
    reported and - after you confirm - installed. If the Wasabi profile does not exist it explains how to create it
    and can create it for you. Excel itself does NOT need to be installed on the machine that runs the script.

.PARAMETER Bucket          Bucket name
.PARAMETER Endpoint        Wasabi S3 endpoint for the bucket's region
.PARAMETER Region          Region name (ap-southeast-1 for Singapore)
.PARAMETER Profile         Profile name from the AWS CLI credentials file (~\.aws\credentials)
.PARAMETER AccessKey       Optional: supply keys directly instead of a profile
.PARAMETER SecretKey       Optional: supply keys directly instead of a profile
.PARAMETER OutputDir       Folder for the report and checkpoint
.PARAMETER Threads         Parallel retention (HEAD) requests. 64 is a good start; Wasabi usually allows 100+
.PARAMETER ListThreads     Parallel listing requests (default 24)
.PARAMETER ListMode        Parallel (default) splits the key space into ranges; Sequential is the plain one-request-at-a-time listing
.PARAMETER ChunkSize       Results per checkpoint save; progress is saved after every batch
.PARAMETER Prefix          Optional key prefix to limit the scan
.PARAMETER TimeZoneId      Time zone for the "local" columns
.PARAMETER PricePerTBMonth Your Wasabi price per TB per month in USD (only used on the separate 'Cost Estimate'
                           sheet; it can also be edited inside the workbook, cell C4 of that sheet)
.PARAMETER NoCostSheet     Do not add the 'Cost Estimate' sheet at all
.PARAMETER FolderDepth     Number of '/' path levels used to group 'Top Folders' and 'TopFolder' in Detail Data (default 1)
.PARAMETER AnonymizeKeys   Hash object key names (preserving folder depth and extension) for safely sharing reports
.PARAMETER AutoInstall     Install missing modules / PowerShell 7 without asking (for unattended runs)
.PARAMETER ExportCsv       Also write the detail rows as a CSV file (the Excel file is always written)
.PARAMETER ExcelDetail     What goes on the 'Detail Data' sheet(s) of the workbook:
                             Auto (default)   = everything if it fits; otherwise the 0-byte delete markers are left out,
                                                and if it STILL does not fit the rows are split over 'Detail Data 1', '2', ...
                             All              = every row, split over several sheets when needed
                             NoDeleteMarkers  = only real data versions (delete markers are 0 bytes), split when needed
                             None             = no detail sheet at all (small, fast workbook; the full CSV is still written)
                           The complete list is ALWAYS written to the CSV whenever the Excel detail is not complete.
.PARAMETER MaxRowsPerSheet Rows per detail sheet (Excel's hard limit is 1,048,575). Default 1,000,000.
.PARAMETER Resume          Reuse the checkpoint from an earlier interrupted run

.EXAMPLE
    .\Get-WasabiRetentionReport.ps1 -Bucket my-backup-bucket -Profile wasabi
.EXAMPLE
    .\Get-WasabiRetentionReport.ps1 -Bucket my-backup-bucket -Profile wasabi -FolderDepth 2 -Resume
.EXAMPLE
    .\Get-WasabiRetentionReport.ps1 -Bucket my-backup-bucket -Profile wasabi -AnonymizeKeys
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)] [string]$Bucket,
    [string]$Endpoint   = "https://s3.eu-west-1.wasabisys.com",
    [string]$Region     = "eu-west-1",
    [string]$Profile    = "wasabi",
    [string]$AccessKey  = "",
    [string]$SecretKey  = "",
    [string]$OutputDir  = "C:\temp",
    [int]   $Threads    = 64,
    [int]   $ListThreads = 24,
    [ValidateSet('Parallel', 'Sequential')]
    [string]$ListMode   = 'Parallel',
    [int]   $ChunkSize  = 2000,
    [string]$Prefix     = "",
    [string]$TimeZoneId = "UTC",
    [double]$PricePerTBMonth = 6.99,
    [ValidateRange(1, 10)]
    [int]   $FolderDepth = 1,
    [switch]$AnonymizeKeys,
    [switch]$NoCostSheet,
    [ValidateSet('Auto', 'All', 'NoDeleteMarkers', 'None')]
    [string]$ExcelDetail = 'Auto',
    [int]   $MaxRowsPerSheet = 1000000,
    [switch]$AutoInstall,
    [switch]$ExportCsv,
    [switch]$Resume
)

$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

# =====================================================================
#  STEP 0 : PREREQUISITE CHECK  (informs the user, installs what is missing, guides profile setup)
# =====================================================================
function Write-Ok($t)   { Write-Host "   [ OK ]  $t" -ForegroundColor Green }
function Write-Bad($t)  { Write-Host "   [FAIL]  $t" -ForegroundColor Red }
function Write-Fix($t)  { Write-Host "   [ .. ]  $t" -ForegroundColor Yellow }
function Write-Info($t) { Write-Host "           $t" -ForegroundColor Gray }

function Confirm-Action([string]$Question) {
    if ($AutoInstall) { return $true }
    if (-not [Environment]::UserInteractive) { return $false }
    try { $a = Read-Host "           $Question [Y/n]" } catch { return $false }
    return ($a -eq '' -or $a -match '^(y|yes)$')
}

function Test-TcpPort([string]$HostName, [int]$Port = 443, [int]$TimeoutMs = 6000) {
    $c = [System.Net.Sockets.TcpClient]::new()
    try   { $t = $c.ConnectAsync($HostName, $Port); return ($t.Wait($TimeoutMs) -and $c.Connected) }
    catch { return $false }
    finally { $c.Dispose() }
}

function Get-PwshPath {
    $c = Get-Command pwsh -ErrorAction SilentlyContinue
    if ($c) { return $c.Source }
    foreach ($p in @("$env:ProgramFiles\PowerShell\7\pwsh.exe", "${env:ProgramFiles(x86)}\PowerShell\7\pwsh.exe")) {
        if ($p -and (Test-Path $p)) { return $p }
    }
    return $null
}

$credFile = Join-Path (Join-Path $HOME '.aws') 'credentials'

function Show-WasabiProfileGuide {
    Write-Host ""
    Write-Host "   HOW TO SET UP A WASABI PROFILE (one time only)" -ForegroundColor Cyan
    Write-Host "   -----------------------------------------------" -ForegroundColor Cyan
    Write-Host "   1. Sign in to the Wasabi console:  https://console.wasabisys.com"
    Write-Host "   2. Left menu > 'Access Keys' > 'Create Access Key'."
    Write-Host "      (Best practice: create a separate READ-ONLY sub-user and make its key. This report only reads.)"
    Write-Host "   3. Copy BOTH values now - the Secret Key is shown only once:"
    Write-Host "         Access Key  (about 20 characters, e.g. 'ABCD1234EFGH5678IJKL')"
    Write-Host "         Secret Key  (about 40 characters)"
    Write-Host "   4. The key needs read permission on the bucket:"
    Write-Host "         s3:ListBucket, s3:ListBucketVersions, s3:GetObject, s3:GetObjectVersion, s3:GetObjectRetention, s3:GetObjectLegalHold"
    Write-Host "   5. Store the keys as a profile. Either let this script do it (answer 'Y' when asked), or run:"
    Write-Host "         Set-AWSCredential -AccessKey <AccessKey> -SecretKey <SecretKey> -StoreAs $Profile -ProfileLocation `"$credFile`"" -ForegroundColor Yellow
    Write-Host "      Or, if you have the AWS CLI:   aws configure --profile $Profile"
    Write-Host "   6. Check the bucket REGION / ENDPOINT in the Wasabi console (Buckets page) and pass it with -Endpoint / -Region."
    Write-Host "      Examples:  ap-southeast-1 = https://s3.ap-southeast-1.wasabisys.com"
    Write-Host "                 us-east-1      = https://s3.us-east-1.wasabisys.com"
    Write-Host "                 eu-central-1   = https://s3.eu-central-1.wasabisys.com"
    Write-Host ""
}

function New-WasabiProfile([string]$Name) {
    try {
        $ak = (Read-Host "           Wasabi Access Key").Trim()
        $sk = [System.Net.NetworkCredential]::new('', (Read-Host "           Wasabi Secret Key (typing is hidden)" -AsSecureString)).Password.Trim()
        if (-not $ak -or -not $sk) { Write-Bad "Access Key or Secret Key was empty - profile not saved."; return $false }
        $dir = Split-Path $credFile -Parent
        if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        Set-AWSCredential -AccessKey $ak -SecretKey $sk -StoreAs $Name -ProfileLocation $credFile
        Write-Ok "Profile '$Name' saved in $credFile"
        return $true
    } catch {
        Write-Bad "Could not save the profile: $($_.Exception.Message)"
        return $false
    }
}

Write-Host "`n[0/4] Checking prerequisites ..." -ForegroundColor Cyan

# ---- 0.1  PowerShell 7 ----
if ($PSVersionTable.PSVersion.Major -lt 7) {
    Write-Bad "PowerShell 7 or newer is required (you are running Windows PowerShell $($PSVersionTable.PSVersion))."
    Write-Info "The script reads thousands of objects in parallel, which only PowerShell 7 can do."
    $pwsh = Get-PwshPath
    if (-not $pwsh) {
        if (Get-Command winget -ErrorAction SilentlyContinue) {
            Write-Fix "PowerShell 7 is not installed on this computer."
            if (Confirm-Action "Install PowerShell 7 now with winget?") {
                & winget install --id Microsoft.PowerShell --source winget --accept-package-agreements --accept-source-agreements
                $pwsh = Get-PwshPath
            }
        } else {
            Write-Info "winget is not available. Download PowerShell 7 from https://aka.ms/powershell and install it."
        }
    }
    if ($pwsh) {
        Write-Fix "Restarting this script in PowerShell 7 ($pwsh) ..."
        $argList = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', $PSCommandPath)
        foreach ($kv in $PSBoundParameters.GetEnumerator()) {
            if ($kv.Value -is [System.Management.Automation.SwitchParameter]) { if ($kv.Value.IsPresent) { $argList += "-$($kv.Key)" } }
            else { $argList += "-$($kv.Key)"; $argList += [string]$kv.Value }
        }
        & $pwsh @argList
        return
    }
    Write-Info "After installing, open 'PowerShell 7' (pwsh) from the Start menu and run this script again."
    return
}
Write-Ok "PowerShell $($PSVersionTable.PSVersion)"

# ---- 0.2  Output folder ----
try {
    if (-not (Test-Path $OutputDir)) { New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null }
    $probe = Join-Path $OutputDir ".write_test_$PID.tmp"
    Set-Content -Path $probe -Value 'x'; Remove-Item $probe -Force
    Write-Ok "Output folder is writable: $OutputDir"
} catch {
    Write-Bad "Cannot write to the output folder '$OutputDir' ($($_.Exception.Message))."
    Write-Info "Choose another folder with  -OutputDir `"$HOME\Documents`"  and run again."
    return
}

# ---- 0.3  PowerShell modules ----
$needed = @(
    @{ Name = 'AWS.Tools.Common'; Required = $true;  Why = 'AWS/Wasabi base module' },
    @{ Name = 'AWS.Tools.S3';     Required = $true;  Why = 'reads the bucket (S3 commands)' },
    @{ Name = 'ImportExcel';      Required = $false; Why = 'builds the Excel report with charts (Excel itself is NOT needed)' }
)
$missing = [System.Collections.Generic.List[object]]::new()
foreach ($m in $needed) {
    $found = Get-Module -ListAvailable -Name $m.Name | Sort-Object Version -Descending | Select-Object -First 1
    if ($found) { Write-Ok ("Module {0} {1}" -f $m.Name, $found.Version) }
    else        { Write-Fix ("Module {0} is MISSING - {1}" -f $m.Name, $m.Why); $missing.Add($m) }
}

if ($missing.Count -gt 0) {
    Write-Host ""
    Write-Info ("Missing: " + (($missing | ForEach-Object { $_.Name }) -join ', '))
    if (-not (Test-TcpPort 'www.powershellgallery.com' 443)) {
        Write-Bad "Cannot reach the PowerShell Gallery (www.powershellgallery.com:443) to download the modules."
        Write-Info "Check your internet / proxy / firewall, or install the modules on a computer that has access:"
        Write-Info "Install-Module $((($missing | ForEach-Object { $_.Name }) -join ', ')) -Scope CurrentUser -Force"
        if ($missing | Where-Object { $_.Required }) { return }
    }
    elseif (Confirm-Action "Install the missing module(s) now (current user only, no admin rights needed)?") {
        try {
            if (-not (Get-PackageProvider -ListAvailable -Name NuGet -ErrorAction SilentlyContinue)) {
                Write-Fix "Installing the NuGet package provider ..."
                Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force | Out-Null
            }
        } catch { Write-Info "NuGet provider step skipped: $($_.Exception.Message)" }
        foreach ($m in $missing) {
            try {
                Write-Fix "Installing $($m.Name) (this can take a minute) ..."
                Install-Module -Name $m.Name -Scope CurrentUser -Force -AllowClobber -Repository PSGallery -ErrorAction Stop
                Write-Ok "$($m.Name) installed"
            } catch {
                Write-Bad "Could not install $($m.Name): $($_.Exception.Message)"
                Write-Info "Install it manually:  Install-Module $($m.Name) -Scope CurrentUser -Force"
            }
        }
    }
    else {
        Write-Info "Not installed. To install manually run:"
        Write-Info "Install-Module $((($missing | ForEach-Object { $_.Name }) -join ', ')) -Scope CurrentUser -Force"
    }
}

foreach ($m in @($needed | Where-Object { $_.Required })) {
    if (-not (Get-Module -ListAvailable -Name $m.Name)) { Write-Bad "Required module $($m.Name) is still missing - cannot continue."; return }
}
Import-Module AWS.Tools.Common, AWS.Tools.S3 -ErrorAction Stop

$haveExcel = [bool](Get-Module -ListAvailable -Name ImportExcel)
if ($haveExcel) { Import-Module ImportExcel }
else { Write-Warning "ImportExcel is not available - CSV files will be written instead of the Excel report." }

# ---- 0.3b  Python 3 + boto3 (runs the fast collector) ----
function Find-PythonExe {
    $cands = [System.Collections.Generic.List[string]]::new()
    foreach ($n in 'python', 'python3') {
        $c = Get-Command $n -ErrorAction SilentlyContinue
        if ($c -and $c.Source -and $c.Source -notmatch 'WindowsApps') { $cands.Add($c.Source) }
    }
    $pl = Get-Command py -ErrorAction SilentlyContinue
    if ($pl) {
        try { $p = & $pl.Source -3 -c "import sys;print(sys.executable)" 2>$null; if ($p) { $cands.Add([string]($p | Select-Object -First 1)) } } catch { }
    }
    foreach ($pat in @("$env:LOCALAPPDATA\Programs\Python\Python3*\python.exe", "$env:ProgramFiles\Python3*\python.exe")) {
        Get-ChildItem -Path $pat -ErrorAction SilentlyContinue | Sort-Object FullName -Descending | ForEach-Object { $cands.Add($_.FullName) }
    }
    foreach ($c in ($cands | Select-Object -Unique)) {
        try {
            $v = [string](& $c -c "import sys;print('%d.%d' % sys.version_info[:2])" 2>$null | Select-Object -First 1)
            if ($v -match '^3\.(\d+)$' -and [int]$Matches[1] -ge 8) { return $c }
        } catch { }
    }
    return $null
}

$script:PyExe = Find-PythonExe
if (-not $script:PyExe) {
    Write-Fix "Python 3.8 or newer is MISSING - the fast collector needs it (one-time install, no admin rights needed)."
    if (Get-Command winget -ErrorAction SilentlyContinue) {
        if (Confirm-Action "Install Python 3.12 now with winget (current user only)?") {
            & winget install -e --id Python.Python.3.12 --scope user --silent --accept-package-agreements --accept-source-agreements
            $script:PyExe = Find-PythonExe
        }
    } else {
        Write-Info "winget is not available. Download Python 3 from https://www.python.org/downloads/ (tick 'Add python.exe to PATH')."
    }
}
if (-not $script:PyExe) {
    Write-Bad "Python 3 is not available - cannot continue."
    Write-Info "Install it (https://www.python.org/downloads/ or: winget install Python.Python.3.12) and run the report again."
    return
}
Write-Ok ("Python {0}  ({1})" -f [string](& $script:PyExe -c "import sys;print('%d.%d.%d' % sys.version_info[:3])" 2>$null | Select-Object -First 1), $script:PyExe)

function Test-Boto3 {
    try { $null = & $script:PyExe -c "import boto3, botocore" 2>$null; return ($LASTEXITCODE -eq 0) } catch { return $false }
}
if (-not (Test-Boto3)) {
    Write-Fix "Python package 'boto3' (the S3 library) is MISSING."
    if (-not (Test-TcpPort 'pypi.org' 443)) {
        Write-Bad "Cannot reach pypi.org to download it. On a computer with internet run:  python -m pip install --user boto3"
    }
    elseif (Confirm-Action "Install boto3 now (current user only)?") {
        & $script:PyExe -m pip install --user --disable-pip-version-check --quiet boto3 *>&1 | ForEach-Object { Write-Info ([string]$_) }
    }
    else { Write-Info "Not installed. To install manually run:  python -m pip install --user boto3" }
}
if (-not (Test-Boto3)) { Write-Bad "boto3 is still missing - cannot continue."; return }
Write-Ok ("boto3 {0}" -f [string](& $script:PyExe -c "import boto3;print(boto3.__version__)" 2>$null | Select-Object -First 1))

# ---- 0.4  Network path to Wasabi ----
try { $epHost = ([uri]$Endpoint).Host } catch { $epHost = $null }
if (-not $epHost) {
    Write-Bad "The endpoint '$Endpoint' is not a valid URL. Example: https://s3.ap-southeast-1.wasabisys.com"
    return
}
if (Test-TcpPort $epHost 443) { Write-Ok "Wasabi endpoint reachable: $epHost" }
else {
    Write-Bad "Cannot reach $epHost on port 443."
    Write-Info "Check the internet / proxy / firewall, and that -Endpoint matches the bucket's region"
    Write-Info "(Wasabi console > Buckets shows the region, e.g. ap-southeast-1 -> https://s3.ap-southeast-1.wasabisys.com)."
    return
}

# ---- 0.5  Wasabi credentials / profile ----
$cred = $null
if ($AccessKey -and $SecretKey) {
    $cred = [Amazon.Runtime.BasicAWSCredentials]::new($AccessKey, $SecretKey)
    Write-Ok "Using the Access Key / Secret Key supplied on the command line"
} else {
    try { $cred = Get-AWSCredential -ProfileName $Profile -ErrorAction Stop } catch { $cred = $null }
    if ($cred) { Write-Ok "Credential profile '$Profile' found" }
    else {
        Write-Bad "Credential profile '$Profile' was not found on this computer."
        if (-not (Test-Path $credFile)) { Write-Info "(There is no credentials file yet: $credFile)" }
        Show-WasabiProfileGuide
        if (Confirm-Action "Do you have your Wasabi Access Key and Secret Key ready and want to create the '$Profile' profile now?") {
            if (New-WasabiProfile $Profile) { try { $cred = Get-AWSCredential -ProfileName $Profile -ErrorAction Stop } catch { $cred = $null } }
        }
        if (-not $cred) {
            Write-Info "Create the profile using the steps above, then run the script again."
            Write-Info "Tip: a different profile name can be used with  -Profile <name>"
            return
        }
    }
}

# ---- 0.6  Can we actually read the bucket with these credentials? ----
function Test-BucketAccess {
    try {
        $null = Get-S3Version -BucketName $Bucket -MaxKey 1 -NoAutoIteration -EndpointUrl $Endpoint -Region $Region -Credential $cred -ErrorAction Stop
        return $null
    } catch { return $_.Exception.Message }
}
$accessErr = Test-BucketAccess
if ($accessErr -and ($accessErr -match 'InvalidAccessKeyId|SignatureDoesNotMatch') -and -not ($AccessKey -and $SecretKey)) {
    Write-Bad "Wasabi rejected the keys stored in profile '$Profile' (wrong or deleted Access Key / Secret Key)."
    if (Confirm-Action "Re-enter the keys and overwrite profile '$Profile'?") {
        if (New-WasabiProfile $Profile) {
            try { $cred = Get-AWSCredential -ProfileName $Profile -ErrorAction Stop } catch { }
            $accessErr = Test-BucketAccess
        }
    }
}
if ($accessErr) {
    Write-Bad "Could not read bucket '$Bucket'."
    switch -Regex ($accessErr) {
        'InvalidAccessKeyId|SignatureDoesNotMatch' { Write-Info "The Access Key / Secret Key is wrong, disabled or deleted. Create a new key in Wasabi console > Access Keys."; break }
        'NoSuchBucket'                              { Write-Info "Bucket '$Bucket' does not exist in this region/account. Check the spelling and the -Endpoint / -Region."; break }
        'AccessDenied|Forbidden'                    { Write-Info "The key is valid but not allowed to read this bucket. It needs: s3:ListBucketVersions, s3:GetObject, s3:GetObjectVersion, s3:GetObjectRetention, s3:GetObjectLegalHold."; break }
        'PermanentRedirect|AuthorizationHeaderMalformed|region|301' { Write-Info "Wrong region / endpoint. Find the bucket's region in Wasabi console > Buckets and pass -Endpoint and -Region."; break }
        'resolve|timed out|timeout|connection|No such host' { Write-Info "Network problem while talking to Wasabi. Check internet / proxy / firewall and retry."; break }
        default                                     { Write-Info "Details: $accessErr" }
    }
    return
}
Write-Ok "Bucket '$Bucket' is readable with these credentials"
Write-Host "   All prerequisites satisfied.`n" -ForegroundColor Green

try   { $tz = [System.TimeZoneInfo]::FindSystemTimeZoneById($TimeZoneId) }
catch { Write-Warning "Time zone '$TimeZoneId' not found, using UTC."; $tz = [System.TimeZoneInfo]::Utc }

$stamp     = Get-Date -Format "yyyyMMdd_HHmmss"
$xlsxFile  = Join-Path $OutputDir "wasabi_retention_report_$stamp.xlsx"
$detailCsv = Join-Path $OutputDir "wasabi_retention_report_$stamp.csv"
$expiryCsv = Join-Path $OutputDir "wasabi_retention_by_expiry_$stamp.csv"
$ckptFile  = Join-Path $OutputDir "wasabi_checkpoint_$Bucket.csv"
$nowUtc    = [datetime]::UtcNow
$inv       = [System.Globalization.CultureInfo]::InvariantCulture

function ConvertTo-UtcDate($value) {
    if ($null -eq $value -or "$value" -eq "") { return $null }
    if ($value -is [datetime]) {
        if ($value.Year -lt 1900) { return $null }
        if ($value.Kind -eq [System.DateTimeKind]::Unspecified) { return [datetime]::SpecifyKind($value, [System.DateTimeKind]::Utc) }
        return $value.ToUniversalTime()
    }
    try { return [datetimeoffset]::Parse([string]$value, $inv).UtcDateTime } catch { return $null }
}
function Format-Local($utc) { if ($null -eq $utc) { return "" }; [System.TimeZoneInfo]::ConvertTimeFromUtc($utc, $tz).ToString("yyyy-MM-dd HH:mm:ss") }
function Format-Utc($utc)   { if ($null -eq $utc) { return "" }; $utc.ToString("yyyy-MM-dd HH:mm:ss") }
function Format-Span([timespan]$ts) {
    $ts = $ts.Duration()
    $d = [int][math]::Floor($ts.TotalDays)
    if ($d -ge 1) { return ("{0} d {1} h" -f $d, $ts.Hours) }
    return ("{0} h {1} min" -f $ts.Hours, $ts.Minutes)
}

# =====================================================================
#  STEPS 1-3 : the fast collector (Python + boto3 + SQLite) - listing, retention, cohorts, totals, CSV files
# =====================================================================
function Format-Size([double]$b) {
    if ($b -ge 1GB) { return ($b / 1GB).ToString('N2', $inv) + ' GB' }
    if ($b -ge 1MB) { return ($b / 1MB).ToString('N2', $inv) + ' MB' }
    if ($b -ge 1KB) { return ($b / 1KB).ToString('N2', $inv) + ' KB' }
    return $b.ToString('N0', $inv) + ' B'
}

# the collector source is embedded here, so the .exe built from this script stays a single file
$collectorSource = @'
#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
wasabi_collect.py  -  fast, low-memory collector used by Get-WasabiRetentionReport-Fast_v4.ps1

What it does (read-only - nothing in the bucket is ever changed):
  [1/4] lists every object version / delete marker, in PARALLEL (the key space is split into ranges)
  [2/4] reads the Object Lock retention of every version with many parallel HEAD requests on ONE
        persistent connection pool, saving progress into a local SQLite file (= the checkpoint)
  [3/4] computes retention cohorts and all totals in SQL (pure S3 metadata, vendor-neutral)
        and writes the detail CSV files + a small summary.json that the PowerShell part turns into Excel

Everything is kept in SQLite on disk, so memory stays small (a few hundred MB) however big the bucket is.
Credentials arrive through the environment (WRR_PY_AK / WRR_PY_SK / WRR_PY_TOKEN), never on the command line.
"""
import argparse
import bisect
import codecs
import collections
import csv
import datetime as _dt
import functools
import heapq
import json
import os
import queue
import re
import sqlite3
import sys
import threading
import time
import zlib
from concurrent.futures import ThreadPoolExecutor, wait, FIRST_COMPLETED

UTC = _dt.timezone.utc
EPOCH = _dt.datetime(1970, 1, 1)
FMT = '%Y-%m-%d %H:%M:%S'
ALPHABET = [chr(c) for c in range(0x20, 0x7F)]
SPLIT_PAGES = 25          # a listing worker that is still not finished after this many pages hands the rest back to be split
PAGE_SIZE = 1000


def out(msg=''):
    sys.stdout.write(str(msg) + '\n')
    sys.stdout.flush()


def fmt_dur(sec):
    sec = max(0, int(sec))
    return '%02d:%02d:%02d' % (sec // 3600, (sec % 3600) // 60, sec % 60)


def fmt_size(b):
    b = float(b)
    for unit, div in (('GB', 1 << 30), ('MB', 1 << 20), ('KB', 1 << 10)):
        if b >= div:
            return '%.2f %s' % (b / div, unit)
    return '%d B' % b


class Heartbeat(object):
    """prints a short 'still working' line every few seconds during long silent steps (keeps the GUI from thinking it hung)"""

    def __init__(self, text, every=20):
        self.text, self.every = text, every
        self._stop = threading.Event()
        self._t = None

    def __enter__(self):
        t0 = time.time()

        def run():
            while not self._stop.wait(self.every):
                out('   ... %s (still working, %ds)' % (self.text, int(time.time() - t0)))
        self._t = threading.Thread(target=run, daemon=True)
        self._t.start()
        return self

    def __exit__(self, *exc):
        self._stop.set()
        return False


# ----------------------------------------------------------------------------------------------
#  time helpers
# ----------------------------------------------------------------------------------------------
def ts_of(d):
    """aware datetime (or string) -> 'YYYY-MM-DD HH:MM:SS' in UTC"""
    if d is None:
        return ''
    if isinstance(d, str):
        iso = to_utc_epoch(d)
        return '' if iso is None else (EPOCH + _dt.timedelta(seconds=iso)).strftime(FMT)
    if d.tzinfo is None:
        d = d.replace(tzinfo=UTC)
    return d.astimezone(UTC).strftime(FMT)


def to_utc_epoch(v):
    """lenient date parser (what ConvertTo-UtcDate does in the PowerShell script): returns epoch seconds or None"""
    if v is None or v == '' or isinstance(v, (int, float, bool)):
        return None
    s = str(v).strip()
    if s.endswith('Z') or s.endswith('z'):
        s = s[:-1] + '+00:00'
    s = re.sub(r'(\.\d{6})\d+', r'\1', s)
    try:
        d = _dt.datetime.fromisoformat(s)
    except ValueError:
        return None
    if d.tzinfo is None:
        d = d.replace(tzinfo=UTC)
    if d.year < 1900:
        return None
    return int((d.astimezone(UTC).replace(tzinfo=None) - EPOCH).total_seconds())


def parse_s(s):
    """'YYYY-MM-DD HH:MM:SS' -> naive datetime"""
    return _dt.datetime(int(s[0:4]), int(s[5:7]), int(s[8:10]), int(s[11:13]), int(s[14:16]), int(s[17:19]))


class TzMap(object):
    """UTC -> local time using a table of (utc_epoch_start, offset_seconds) written by PowerShell from the real Windows time zone"""

    def __init__(self, segments):
        segs = sorted([int(a), int(b)] for a, b in segments) or [[-10 ** 12, 0]]
        self.starts = [s[0] for s in segs]
        self.offs = [s[1] for s in segs]
        self.local_str = functools.lru_cache(maxsize=400000)(self._local_str)

    def offset(self, epoch):
        i = bisect.bisect_right(self.starts, epoch) - 1
        return self.offs[i if i >= 0 else 0]

    def _local_str(self, s):
        if not s:
            return ''
        d = parse_s(s)
        e = int((d - EPOCH).total_seconds())
        return str(d + _dt.timedelta(seconds=self.offset(e)))


# ----------------------------------------------------------------------------------------------
#  SQLite
# ----------------------------------------------------------------------------------------------
SCHEMA = """
CREATE TABLE IF NOT EXISTS v(
  id INTEGER PRIMARY KEY,
  key TEXT NOT NULL, vid TEXT NOT NULL,
  is_latest INTEGER NOT NULL, is_dm INTEGER NOT NULL,
  size INTEGER NOT NULL, lm TEXT NOT NULL, sc TEXT NOT NULL, etag TEXT NOT NULL,
  mode TEXT NOT NULL DEFAULT '', until TEXT NOT NULL DEFAULT '', hold TEXT NOT NULL DEFAULT '', err TEXT NOT NULL DEFAULT '',
  ret INTEGER NOT NULL DEFAULT 0,      -- 0 = retention not read yet, 1 = read, 2 = failed
  st INTEGER NOT NULL DEFAULT 0,       -- 0 = live, 1 = deleted (delete marker on top), 2 = old version
  lg INTEGER NOT NULL DEFAULT 2        -- 0 = locked, 1 = expired, 2 = no retention, 3 = unknown / error
);
CREATE TABLE IF NOT EXISTS meta(k TEXT PRIMARY KEY, v TEXT);
"""


def open_db(path, work_dir=None):
    con = sqlite3.connect(path, timeout=120)
    con.execute('PRAGMA journal_mode=WAL')
    con.execute('PRAGMA synchronous=NORMAL')
    con.execute('PRAGMA temp_store=FILE')
    con.execute('PRAGMA cache_size=-262144')
    if work_dir:
        try:
            con.execute("PRAGMA temp_store_directory='%s'" % work_dir.replace("'", "''"))
        except sqlite3.Error:
            pass
    con.executescript(SCHEMA)
    return con


def meta_get(con, k, default=None):
    r = con.execute('SELECT v FROM meta WHERE k=?', (k,)).fetchone()
    return r[0] if r else default


def meta_set(con, k, v):
    con.execute('INSERT OR REPLACE INTO meta(k,v) VALUES(?,?)', (k, str(v)))
    con.commit()


# ----------------------------------------------------------------------------------------------
#  S3 client
# ----------------------------------------------------------------------------------------------
def make_client(a):
    import boto3
    from botocore.config import Config
    ak, sk, tok = os.environ.get('WRR_PY_AK'), os.environ.get('WRR_PY_SK'), os.environ.get('WRR_PY_TOKEN')
    if ak and sk:
        session = boto3.session.Session(aws_access_key_id=ak, aws_secret_access_key=sk,
                                        aws_session_token=tok or None, region_name=a.region)
    else:
        session = boto3.session.Session(profile_name=a.profile or None, region_name=a.region)
    cfg = Config(max_pool_connections=max(a.threads, a.list_threads) + 16,
                 retries={'max_attempts': 6, 'mode': 'standard'},
                 connect_timeout=15, read_timeout=90, tcp_keepalive=True,
                 s3={'addressing_style': a.addressing}, user_agent_extra='WasabiRetentionReport/4')
    return session.client('s3', endpoint_url=a.endpoint, config=cfg)


FATAL_CODES = ('AccessDenied', 'NoSuchBucket', 'InvalidAccessKeyId', 'SignatureDoesNotMatch', 'AllAccessDisabled')


def err_text(e):
    resp = getattr(e, 'response', None)
    if isinstance(resp, dict):
        code = (resp.get('Error') or {}).get('Code') or ''
        status = (resp.get('ResponseMetadata') or {}).get('HTTPStatusCode')
        msg = (resp.get('Error') or {}).get('Message') or ''
        return ('%s (HTTP %s) %s' % (code, status, msg)).strip()[:300]
    return ('%s: %s' % (type(e).__name__, e))[:300]


def is_fatal(e):
    resp = getattr(e, 'response', None)
    if isinstance(resp, dict):
        code = (resp.get('Error') or {}).get('Code') or ''
        return code in FATAL_CODES or code == '403'
    return False


# ----------------------------------------------------------------------------------------------
#  [1/4] parallel listing
# ----------------------------------------------------------------------------------------------
def common_prefix(a, b):
    n = min(len(a), len(b))
    i = 0
    while i < n and a[i] == b[i]:
        i += 1
    return a[:i]


def pred(b):
    """a string just below b (so 'KeyMarker = pred(b)' lists keys >= b)"""
    return b[:-1] + chr(ord(b[-1]) - 1) + '\U0010ffff'


def split_points(lo, hi):
    """boundaries b with lo < b < hi (hi=None means 'no upper limit'), going deeper along lo when the top level has no room"""
    c = common_prefix(lo, hi) if hi is not None else ''
    best = []
    j = len(c)
    while j <= len(lo):
        base = lo[:j]
        pts = [base + ch for ch in ALPHABET if base + ch > lo and (hi is None or base + ch < hi)]
        if len(pts) >= 4:
            return pts
        if len(pts) > len(best):
            best = pts
        j += 1
    return best


def split_task(task):
    prefix, km, vm, hi, nosplit = task
    pts = split_points(km, hi)
    if not pts:
        return [(prefix, km, vm, hi, True)]
    subs = [(prefix, km, vm, pts[0], False)]
    for i, b in enumerate(pts):
        nxt = pts[i + 1] if i + 1 < len(pts) else hi
        subs.append((prefix, pred(b), None, nxt, False))
    return subs


def initial_tasks(prefix, parallel):
    if not parallel:
        return [(prefix, None, None, None, True)]
    bounds = [prefix + ch for ch in ALPHABET]
    tasks = [(prefix, None, None, bounds[0], False)]
    for i, b in enumerate(bounds):
        nxt = bounds[i + 1] if i + 1 < len(bounds) else None
        tasks.append((prefix, pred(b), None, nxt, False))
    return tasks


class ListCtx(object):
    def __init__(self, s3, bucket, q):
        self.s3, self.bucket, self.q = s3, bucket, q
        self.abort = False
        self.lock = threading.Lock()
        self.pages = self.nv = self.nd = 0

    def list_page(self, kw):
        last = None
        for attempt in range(1, 6):
            if self.abort:
                raise RuntimeError('aborted')
            try:
                return self.s3.list_object_versions(**kw)
            except Exception as e:      # noqa
                if is_fatal(e):
                    raise
                last = e
                time.sleep(min(30, 2 * attempt))
        raise last

    def emit(self, rows, nv, nd):
        with self.lock:
            self.pages += 1
            self.nv += nv
            self.nd += nd
        if rows:
            self.q.put(rows)


def scan(task, ctx):
    prefix, km, vm, hi, nosplit = task
    pages = 0
    while True:
        kw = {'Bucket': ctx.bucket, 'MaxKeys': PAGE_SIZE}
        if prefix:
            kw['Prefix'] = prefix
        if km:
            kw['KeyMarker'] = km
        if vm:
            kw['VersionIdMarker'] = vm
        resp = ctx.list_page(kw)
        pages += 1
        rows, nv, nd, past = [], 0, 0, False
        for it in resp.get('Versions') or ():
            k = it['Key']
            if hi is not None and k >= hi:
                past = True
                continue
            rows.append((k, it['VersionId'], 1 if it.get('IsLatest') else 0, 0, int(it.get('Size') or 0),
                         ts_of(it.get('LastModified')), it.get('StorageClass') or '', (it.get('ETag') or '').strip('"'), 0))
            nv += 1
        for it in resp.get('DeleteMarkers') or ():
            k = it['Key']
            if hi is not None and k >= hi:
                past = True
                continue
            rows.append((k, it['VersionId'], 1 if it.get('IsLatest') else 0, 1, 0,
                         ts_of(it.get('LastModified')), '', '', 1))
            nd += 1
        ctx.emit(rows, nv, nd)
        if past or not resp.get('IsTruncated'):
            return None
        km = resp.get('NextKeyMarker')
        vm = resp.get('NextVersionIdMarker') or None
        if not km or (hi is not None and km >= hi):
            return None
        if pages >= SPLIT_PAGES and not nosplit:
            return (prefix, km, vm, hi, False)


def run_listing(s3, bucket, prefix, db_path, work_dir, workers, parallel=True, print_every=2.0):
    q = queue.Queue(maxsize=64)
    ctx = ListCtx(s3, bucket, q)
    holder = {}

    def writer():
        con = open_db(db_path, work_dir)
        ins = 'INSERT INTO v(key,vid,is_latest,is_dm,size,lm,sc,etag,ret) VALUES (?,?,?,?,?,?,?,?,?)'
        since = 0
        try:
            while True:
                rows = q.get()
                if rows is None:
                    break
                if 'err' in holder:
                    continue                      # keep draining so the producers never block
                try:
                    con.executemany(ins, rows)
                    since += len(rows)
                    if since >= 200000:
                        con.commit()
                        since = 0
                except Exception as e:          # noqa
                    holder['err'] = e
                    ctx.abort = True
            con.commit()
        finally:
            con.close()

    wt = threading.Thread(target=writer, daemon=True)
    wt.start()
    todo = collections.deque(initial_tasks(prefix, parallel))
    futures = set()
    last_print = 0.0
    last_shown = None
    try:
        with ThreadPoolExecutor(max_workers=max(1, workers)) as ex:
            try:
                while todo or futures:
                    while todo and len(futures) < workers * 2:
                        futures.add(ex.submit(scan, todo.popleft(), ctx))
                    done, futures = wait(futures, timeout=print_every, return_when=FIRST_COMPLETED)
                    for f in done:
                        rem = f.result()
                        if rem is not None:
                            for t in reversed(split_task(rem)):
                                todo.appendleft(t)
                    now = time.time()
                    if now - last_print >= print_every and (ctx.pages, ctx.nv, ctx.nd) != last_shown:
                        last_print = now
                        last_shown = (ctx.pages, ctx.nv, ctx.nd)
                        out('   page %d: %d versions, %d delete markers so far' % last_shown)
                    if 'err' in holder:
                        raise holder['err']
            except BaseException:
                ctx.abort = True
                raise
    finally:
        q.put(None)
        wt.join()
    if 'err' in holder:
        raise holder['err']
    out('   page %d: %d versions, %d delete markers so far' % (ctx.pages, ctx.nv, ctx.nd))
    return ctx.nv, ctx.nd


def prepare_after_listing(con):
    """unique index (+ removal of any duplicate caused by overlapping ranges), key status, delete-marker table"""
    with Heartbeat('indexing the listing'):
        try:
            con.execute('CREATE UNIQUE INDEX IF NOT EXISTS v_kv ON v(key, vid)')
        except sqlite3.IntegrityError:
            n0 = con.execute('SELECT COUNT(*) FROM v').fetchone()[0]
            con.execute('DELETE FROM v WHERE id NOT IN (SELECT MIN(id) FROM v GROUP BY key, vid)')
            con.commit()
            n1 = con.execute('SELECT COUNT(*) FROM v').fetchone()[0]
            out('   NOTE: %d duplicate listing entries were removed' % (n0 - n1))
            con.execute('CREATE UNIQUE INDEX IF NOT EXISTS v_kv ON v(key, vid)')
        con.execute('DROP TABLE IF EXISTS dk')
        con.execute('CREATE TABLE dk(key TEXT PRIMARY KEY, lm TEXT NOT NULL) WITHOUT ROWID')
        con.execute('INSERT INTO dk SELECT key, MAX(lm) FROM v WHERE is_dm=1 AND is_latest=1 GROUP BY key')
        con.execute('UPDATE v SET st = CASE WHEN EXISTS(SELECT 1 FROM dk WHERE dk.key=v.key) THEN 1 '
                    'WHEN is_latest=1 THEN 0 ELSE 2 END WHERE is_dm=0')
        con.commit()


# ----------------------------------------------------------------------------------------------
#  [2/4] retention
# ----------------------------------------------------------------------------------------------
def import_old_checkpoint(con, path):
    """re-use the retention results of the old PowerShell checkpoint CSV (Key,VersionId,Mode,Until,Hold,Error)"""
    st = os.stat(path)
    sig = '%s|%d|%d' % (os.path.basename(path), st.st_size, int(st.st_mtime))
    if meta_get(con, 'imported_ckpt') == sig:
        return
    out('   Importing the retention results of the earlier run (%s) ...' % os.path.basename(path))
    con.execute('DROP TABLE IF EXISTS ck')
    con.execute('CREATE TABLE ck(key TEXT, vid TEXT, mode TEXT, until TEXT, hold TEXT)')
    n = 0
    batch = []
    with open(path, 'r', newline='', encoding='utf-8-sig') as f:
        for r in csv.DictReader(f):
            if r.get('Error'):
                continue
            e = to_utc_epoch(r.get('Until'))
            until = '' if e is None else (EPOCH + _dt.timedelta(seconds=e)).strftime(FMT)
            batch.append((r.get('Key', ''), r.get('VersionId', ''), r.get('Mode') or '', until, r.get('Hold') or ''))
            if len(batch) >= 50000:
                con.executemany('INSERT INTO ck VALUES (?,?,?,?,?)', batch)
                n += len(batch)
                batch = []
        if batch:
            con.executemany('INSERT INTO ck VALUES (?,?,?,?,?)', batch)
            n += len(batch)
    con.commit()
    with Heartbeat('matching the earlier results'):
        con.execute('CREATE INDEX ck_kv ON ck(key, vid)')
        maxid = con.execute('SELECT COALESCE(MAX(id),0) FROM v').fetchone()[0]
        step = 250000
        for lo in range(0, maxid + 1, step):
            con.execute(
                "UPDATE v SET ret=1, err='', "
                "mode=COALESCE((SELECT mode FROM ck WHERE ck.key=v.key AND ck.vid=v.vid LIMIT 1),''), "
                "until=COALESCE((SELECT until FROM ck WHERE ck.key=v.key AND ck.vid=v.vid LIMIT 1),''), "
                "hold=COALESCE((SELECT hold FROM ck WHERE ck.key=v.key AND ck.vid=v.vid LIMIT 1),'') "
                "WHERE id>? AND id<=? AND is_dm=0 AND ret<>1 "
                "AND EXISTS(SELECT 1 FROM ck WHERE ck.key=v.key AND ck.vid=v.vid)", (lo, lo + step))
            con.commit()
    con.execute('DROP TABLE ck')
    con.commit()
    meta_set(con, 'imported_ckpt', sig)
    out('   Imported %d earlier retention results.' % n)


def head_one(s3, bucket, row):
    rid, key, vid = row
    err = ''
    for attempt in range(1, 4):
        try:
            r = s3.head_object(Bucket=bucket, Key=key, VersionId=vid)
            d = r.get('ObjectLockRetainUntilDate')
            until = ''
            if d is not None and getattr(d, 'year', 2000) > 1900:
                until = ts_of(d)
            return (rid, r.get('ObjectLockMode') or '', until, r.get('ObjectLockLegalHoldStatus') or '', '', 1)
        except Exception as e:           # noqa
            err = err_text(e)
            resp = getattr(e, 'response', None)
            status = (resp or {}).get('ResponseMetadata', {}).get('HTTPStatusCode') if isinstance(resp, dict) else None
            if status in (400, 403, 404):
                break                    # permanent - retrying will not help
            time.sleep(1.5 * attempt)
    return (rid, '', '', '', err or 'unknown error', 2)


def run_retention(con, s3, bucket, threads, chunk, resume):
    done0 = con.execute('SELECT COUNT(*) FROM v WHERE is_dm=0 AND ret=1').fetchone()[0]
    total = con.execute('SELECT COUNT(*) FROM v WHERE is_dm=0 AND ret<>1').fetchone()[0]
    if resume and done0 > 0:
        out('')
        out('Resuming: %d versions already in checkpoint.' % done0)
    out('')
    out('[2/4] Reading retention for %d versions (%d threads) ...' % (total, threads))
    if total == 0:
        return 0
    t0 = time.time()
    state = {'last_id': 0, 'exhausted': False}
    BLOCK = 20000

    def next_block():
        rows = con.execute('SELECT id,key,vid FROM v WHERE is_dm=0 AND ret<>1 AND id>? ORDER BY id LIMIT ?',
                           (state['last_id'], BLOCK)).fetchall()
        if not rows:
            state['exhausted'] = True
        else:
            state['last_id'] = rows[-1][0]
        return collections.deque(rows)

    buf = collections.deque()
    pending = set()
    results = []
    n_done = n_ok = 0
    window = collections.deque([(t0, 0)])
    last_print = last_commit = t0
    first_err = None
    upd = 'UPDATE v SET mode=?, until=?, hold=?, err=?, ret=? WHERE id=?'
    with ThreadPoolExecutor(max_workers=threads) as ex:
        while True:
            while len(pending) < threads * 4:
                if not buf:
                    if state['exhausted']:
                        break
                    buf = next_block()
                    if not buf:
                        break
                pending.add(ex.submit(head_one, s3, bucket, buf.popleft()))
            if not pending:
                break
            done, pending = wait(pending, timeout=2.0, return_when=FIRST_COMPLETED)
            for f in done:
                r = f.result()
                results.append((r[1], r[2], r[3], r[4], r[5], r[0]))
                n_done += 1
                if r[5] == 1:
                    n_ok += 1
                elif first_err is None:
                    first_err = r[4]
            now = time.time()
            if (n_done >= 100 and n_ok == 0 and n_done <= 100 + threads * 4 and first_err
                    and re.search(r'403|AccessDenied|InvalidAccessKeyId|SignatureDoesNotMatch|AllAccessDisabled', first_err)):
                raise RuntimeError('None of the first %d requests succeeded: %s' % (n_done, first_err))
            if len(results) >= chunk or (results and now - last_commit >= 10):
                con.executemany(upd, results)
                con.commit()
                results = []
                last_commit = now
            if now - last_print >= 3.0 or (not pending and state['exhausted'] and not buf):
                last_print = now
                window.append((now, n_done))
                while len(window) > 2 and now - window[0][0] > 90:
                    window.popleft()
                span = max(0.001, window[-1][0] - window[0][0])
                rate = (window[-1][1] - window[0][1]) / span if len(window) > 1 else n_done / max(0.001, now - t0)
                rate = max(rate, 0.001)
                eta = (total - n_done) / rate
                out('   %d / %d  |  %.1f versions/sec  |  ETA %s' % (n_done, total, rate, fmt_dur(eta)))
    if results:
        con.executemany(upd, results)
        con.commit()
    out('   %d / %d  |  %.1f versions/sec  |  ETA 00:00:00' % (n_done, total, n_done / max(0.001, time.time() - t0)))
    bad = con.execute('SELECT COUNT(*) FROM v WHERE is_dm=0 AND ret<>1').fetchone()[0]
    if bad:
        out('   %d versions could not be read (first problem: %s)' % (bad, first_err))
    return bad


# ----------------------------------------------------------------------------------------------
#  [3/4] vendor-neutral folder & retention cohort helpers (pure S3 metadata)
# ----------------------------------------------------------------------------------------------
import hashlib


def folder_prefix(key, depth):
    """Return the first `depth` path segments of an S3 key, or '(bucket root)'."""
    parts = key.split('/')
    if len(parts) <= 1:
        return '(bucket root)'
    return '/'.join(parts[:min(depth, len(parts) - 1)])


def anonymize_key(key, depth):
    """Preserve folder structure up to `depth` and file extension, hashing the rest."""
    parts = key.split('/')
    keep = parts[:min(depth, max(0, len(parts) - 1))]
    rest = '/'.join(parts[len(keep):])
    _, ext = os.path.splitext(parts[-1])
    ext = ext if len(ext) <= 12 else ''
    digest = hashlib.sha256(key.encode('utf-8', errors='replace')).hexdigest()[:12]
    leaf = 'obj_' + digest + ext
    if keep:
        return '/'.join(keep) + '/' + leaf
    return leaf


# ----------------------------------------------------------------------------------------------
#  aggregation + exports
# ----------------------------------------------------------------------------------------------
def tag(s):
    return 's:' + s            # keeps PowerShell's ConvertFrom-Json from turning date-like text into dates


def compute_lock_columns(con, now_s):
    con.execute("UPDATE v SET lg = CASE WHEN ret<>1 OR err<>'' THEN 3 WHEN until<>'' AND until>? THEN 0 "
                "WHEN hold='ON' THEN 0 WHEN until<>'' THEN 1 ELSE 2 END WHERE is_dm=0", (now_s,))
    con.commit()


def aggregate(con, now_s, tz, folder_depth=1):
    mxB = [[0] * 4 for _ in range(3)]
    mxV = [[0] * 4 for _ in range(3)]
    for st, lg, n, b in con.execute('SELECT st,lg,COUNT(*),COALESCE(SUM(size),0) FROM v WHERE is_dm=0 GROUP BY st,lg'):
        mxB[st][lg] = int(b)
        mxV[st][lg] = int(n)

    # Top folders using configurable folder_depth (works across nested prefixes)
    fmap = {}
    for key, size, st, lg in con.execute('SELECT key, size, st, lg FROM v WHERE is_dm=0'):
        fn = folder_prefix(key, folder_depth)
        acc = fmap.get(fn)
        if acc is None:
            acc = [0, 0, 0, 0, 0]
            fmap[fn] = acc
        sz = int(size)
        acc[0] += 1
        acc[1] += sz
        if st == 0:
            acc[2] += sz
        elif lg == 0:
            acc[3] += sz
        elif lg in (1, 2):
            acc[4] += sz

    heap, rest_n, rest = [], 0, [0] * 5
    ctr = 0
    for fn, acc in fmap.items():
        ctr += 1
        item = (acc[1], ctr, (fn, acc))
        if len(heap) < 15:
            heapq.heappush(heap, item)
        else:
            old_acc = heapq.heappushpop(heap, item)[2][1]
            rest_n += 1
            for i in range(5):
                rest[i] += old_acc[i]
    top = [it[2] for it in sorted(heap, reverse=True)]
    folders_top = [[tag(fn)] + acc for fn, acc in top]

    # Retention cohorts: pure S3 metadata grouped by (write_date, lock_mode, expiry_date, lock_state)
    STATE_LABEL = ('Locked', 'Expired', 'No retention', 'Unknown')
    cmap = {}
    q_coh = (
        "SELECT substr(lm,1,14)||'00', mode, "
        "CASE WHEN until<>'' THEN substr(until,1,14)||printf('%02d',(CAST(substr(until,15,2) AS INTEGER)/15)*15) ELSE '' END, "
        "lg, hold, st, COUNT(*), SUM(size) "
        "FROM v WHERE is_dm=0 GROUP BY 1,2,3,4,5,6"
    )
    for lm_h, mode, u_b15, lg, hold, st, cnt, sz in con.execute(q_coh):
        w_day = tz.local_str(lm_h + ':00')[:10] if lm_h else ''
        e_day = tz.local_str(u_b15 + ':00')[:10] if u_b15 else ''
        if lg == 0 and hold == 'ON' and not u_b15:
            st_lbl = 'Locked (Legal Hold)'
        else:
            st_lbl = STATE_LABEL[lg] if 0 <= lg <= 3 else 'Unknown'
        ck = (w_day, mode or '', e_day, st_lbl)
        cacc = cmap.get(ck)
        if cacc is None:
            cacc = [0, 0, 0, 0]   # versions, total_b, live_b, del_old_b
            cmap[ck] = cacc
        c_cnt = int(cnt)
        c_sz = int(sz or 0)
        cacc[0] += c_cnt
        cacc[1] += c_sz
        if st == 0:
            cacc[2] += c_sz
        else:
            cacc[3] += c_sz

    cohorts = []
    for (w_day, mode, e_day, st_lbl), cacc in sorted(cmap.items(), key=lambda kv: (kv[0][0], kv[0][2], kv[0][1]), reverse=True):
        cohorts.append({
            'write_date': tag(w_day),
            'mode': tag(mode),
            'expiry_date': tag(e_day),
            'state': tag(st_lbl),
            'versions': cacc[0],
            'total_b': cacc[1],
            'live_b': cacc[2],
            'del_old_b': cacc[3],
        })

    tl = ({}, {})
    q = ("SELECT CASE WHEN st=0 THEN 0 ELSE 1 END, substr(until,1,14)||printf('%02d',(CAST(substr(until,15,2) AS INTEGER)/15)*15), SUM(size) "
         "FROM v WHERE is_dm=0 AND lg=0 AND until<>'' AND until>? GROUP BY 1,2")
    for g, b15, sz in con.execute(q, (now_s,)):
        day = tz.local_str(b15 + ':00')[:10]
        tl[g][day] = tl[g].get(day, 0) + int(sz)
    modes = [r[0] for r in con.execute("SELECT DISTINCT mode FROM v WHERE is_dm=0 AND st<>0 AND lg=0 AND mode<>''")]
    legal = con.execute("SELECT COALESCE(SUM(size),0) FROM v WHERE is_dm=0 AND st<>0 AND lg=0 AND hold='ON' AND NOT (until<>'' AND until>?)",
                        (now_s,)).fetchone()[0]
    n_ver = con.execute('SELECT COUNT(*) FROM v WHERE is_dm=0').fetchone()[0]
    n_dm = con.execute('SELECT COUNT(*) FROM v WHERE is_dm=1').fetchone()[0]
    n_err = con.execute('SELECT COUNT(*) FROM v WHERE is_dm=0 AND lg=3').fetchone()[0]
    return {
        'counts': {'versions': n_ver, 'delete_markers': n_dm, 'errors': n_err, 'detail_total': n_ver + n_dm},
        'mxB': mxB, 'mxV': mxV,
        'folders_top': folders_top, 'folders_rest_count': rest_n, 'folders_rest_sums': rest,
        'cohorts': cohorts,
        'tl_act': [[tag(d), b] for d, b in sorted(tl[0].items())],
        'tl_del': [[tag(d), b] for d, b in sorted(tl[1].items())],
        'modes': sorted(modes), 'legal_del_bytes': int(legal),
    }


DETAIL_HEADERS = ['TopFolder', 'Key', 'VersionId', 'Status', 'IsLatest', 'SizeBytes', 'SizeGB', 'StorageClass',
                  'LastModifiedUTC', 'LastModifiedLocal', 'KeyDeletedOnLocal', 'LockMode', 'LockState', 'RetainUntilUTC',
                  'RetainUntilLocal', 'DaysRemaining', 'LegalHold', 'ETag', 'Error']
STATUS_TEXT = ('Active', 'Deleted (delete marker on top)', 'Noncurrent (overwritten)')


def trim_num(x, nd):
    s = ('%.' + str(nd) + 'f') % x
    s = s.rstrip('0').rstrip('.')
    return s or '0'


def build_row(r, tz, now_s, now_dt, folder_depth=1, anon=False):
    key, vid, is_latest, is_dm, size, lm, sc, etag, mode, until, hold, err, ret, st, dk_lm = r
    top_f = folder_prefix(key, folder_depth)
    out_key = anonymize_key(key, folder_depth) if anon else key
    lat = 'True' if is_latest else 'False'
    if is_dm:
        loc = tz.local_str(lm)
        return [top_f, out_key, vid, 'DeleteMarker', lat, 0, '0', '', lm, loc, loc, '', 'n/a', '', '', '', '', '', '']
    if ret != 1 or err:
        state = 'ERROR'
    elif until and until > now_s:
        state = 'Locked'
    elif hold == 'ON':
        state = 'Locked (Legal Hold)'
    elif until:
        state = 'Expired'
    else:
        state = 'NoRetention'
    days = ''
    if until and until > now_s:
        days = trim_num((parse_s(until) - now_dt).total_seconds() / 86400.0, 2)
    return [top_f, out_key, vid, STATUS_TEXT[st], lat, size, trim_num(size / 1073741824.0, 4), sc, lm, tz.local_str(lm),
            tz.local_str(dk_lm) if (st == 1 and dk_lm) else '', mode, state, until, tz.local_str(until) if until else '',
            days, hold, etag, err if err else ('not read' if ret != 1 else '')]


def export_details(con, a, tz, now_s, now_dt, counts, work_dir):
    total = counts['detail_total']
    n_dm = counts['delete_markers']
    mode = a.excel_detail
    if not a.have_excel or mode == 'None':
        excel_rows, dropped, include_dm = 0, ('all rows (-ExcelDetail None)' if mode == 'None' else ''), False
    elif mode == 'All':
        excel_rows, dropped, include_dm = total, '', True
    elif mode == 'NoDeleteMarkers' or (mode == 'Auto' and total > a.max_rows):
        excel_rows, dropped, include_dm = total - n_dm, 'the delete-marker rows', False
    else:
        excel_rows, dropped, include_dm = total, '', True
    need_csv = (not a.have_excel) or a.export_csv or excel_rows < total
    if a.stage == 'export':
        need_csv = True
    parts, full = [], None
    csv_path = os.path.join(a.out_dir, 'wasabi_retention_report_%s.csv' % a.stamp)
    expiry_path = os.path.join(a.out_dir, 'wasabi_retention_by_expiry_%s.csv' % a.stamp)
    want_parts = a.have_excel and excel_rows > 0 and a.stage != 'export'
    info = {'rows_total': total, 'rows_excel': excel_rows, 'dropped': dropped, 'need_csv': need_csv,
            'csv': csv_path if need_csv else None, 'expiry_csv': None, 'parts': []}
    if not need_csv and not want_parts:
        return info
    fh_full = None
    w_full = None
    if need_csv:
        fh_full = open(csv_path, 'w', newline='', encoding='utf-8-sig')
        w_full = csv.writer(fh_full, lineterminator='\r\n')
        w_full.writerow(DETAIL_HEADERS)
    cur = {'fh': None, 'w': None, 'n': 0, 'no': 0}

    def open_part():
        cur['no'] += 1
        p = os.path.join(work_dir, 'detail_part%02d.csv' % cur['no'])
        cur['fh'] = open(p, 'w', newline='', encoding='utf-8-sig')
        cur['w'] = csv.writer(cur['fh'], lineterminator='\r\n')
        cur['w'].writerow(DETAIL_HEADERS)
        cur['n'] = 0
        parts.append({'path': p, 'rows': 0})

    def close_part():
        if cur['fh']:
            cur['fh'].close()
            parts[-1]['rows'] = cur['n']
            cur['fh'] = None

    q = ('SELECT v.key,v.vid,v.is_latest,v.is_dm,v.size,v.lm,v.sc,v.etag,v.mode,v.until,v.hold,v.err,v.ret,v.st,dk.lm '
         'FROM v LEFT JOIN dk ON dk.key=v.key ORDER BY v.key, v.lm')
    n = 0
    last = time.time()
    with Heartbeat('sorting and writing the detail rows'):
        for r in con.execute(q):
            row = build_row(r, tz, now_s, now_dt, folder_depth=a.folder_depth, anon=a.anonymize_keys)
            if w_full:
                w_full.writerow(row)
            if want_parts and (include_dm or not r[3]):
                if cur['fh'] is None or cur['n'] >= a.max_rows:
                    close_part()
                    open_part()
                cur['w'].writerow(row)
                cur['n'] += 1
            n += 1
            if n % 250000 == 0 and time.time() - last > 5:
                last = time.time()
                out('   Writing detail rows: %d / %d' % (n, total))
    close_part()
    if fh_full:
        fh_full.close()
    info['parts'] = parts
    if need_csv:
        exp = {}
        q = ("SELECT substr(until,1,14)||printf('%02d',(CAST(substr(until,15,2) AS INTEGER)/15)*15), mode, COUNT(*), SUM(size) "
             "FROM v WHERE is_dm=0 AND lg=0 AND until<>'' GROUP BY 1,2")
        for b15, md, cnt, sz in con.execute(q):
            day = tz.local_str(b15 + ':00')[:10]
            e = exp.setdefault(day, {'modes': set(), 'n': 0, 'b': 0})
            if md:
                e['modes'].add(md)
            e['n'] += int(cnt)
            e['b'] += int(sz)
        if exp:
            with open(expiry_path, 'w', newline='', encoding='utf-8-sig') as f:
                w = csv.writer(f, lineterminator='\r\n')
                w.writerow(['ExpiryDateLocal', 'LockModes', 'Versions', 'SizeGB'])
                for day in sorted(exp):
                    e = exp[day]
                    w.writerow([day, ','.join(sorted(e['modes'])), e['n'], trim_num(e['b'] / 1073741824.0, 3)])
            info['expiry_csv'] = expiry_path
    return info


# ----------------------------------------------------------------------------------------------
#  main
# ----------------------------------------------------------------------------------------------
def parse_args(argv=None):
    p = argparse.ArgumentParser()
    p.add_argument('--bucket', required=True)
    p.add_argument('--endpoint', required=True)
    p.add_argument('--region', default='us-east-1')
    p.add_argument('--profile', default='')
    p.add_argument('--prefix', default='')
    p.add_argument('--out-dir', required=True)
    p.add_argument('--work-dir', required=True)
    p.add_argument('--summary', required=True)
    p.add_argument('--tz-file', required=True)
    p.add_argument('--now', required=True, help='UTC start time, YYYY-MM-DD HH:MM:SS')
    p.add_argument('--stamp', required=True)
    p.add_argument('--threads', type=int, default=64)
    p.add_argument('--list-threads', type=int, default=24)
    p.add_argument('--list-mode', default='parallel', choices=['parallel', 'sequential'])
    p.add_argument('--chunk', type=int, default=2000)
    p.add_argument('--folder-depth', type=int, default=1)
    p.add_argument('--anonymize-keys', action='store_true')
    p.add_argument('--resume', action='store_true')
    p.add_argument('--import-checkpoint', default='')
    p.add_argument('--excel-detail', default='Auto', choices=['Auto', 'All', 'NoDeleteMarkers', 'None'])
    p.add_argument('--max-rows', type=int, default=1000000)
    p.add_argument('--have-excel', action='store_true')
    p.add_argument('--export-csv', action='store_true')
    p.add_argument('--addressing', default='path', choices=['path', 'virtual'])
    p.add_argument('--stage', default='all', choices=['all', 'export'])
    return p.parse_args(argv)


def db_path_for(a):
    safe = re.sub(r'[^A-Za-z0-9._-]', '_', a.bucket)
    return os.path.join(a.out_dir, 'wasabi_checkpoint_%s.sqlite' % safe)


def main(argv=None, client_factory=None):
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    except Exception:            # noqa
        pass
    a = parse_args(argv)
    os.makedirs(a.work_dir, exist_ok=True)
    now_s = a.now
    now_dt = parse_s(now_s)
    with open(a.tz_file, 'r', encoding='utf-8') as f:
        tz = TzMap(json.load(f))
    dbp = db_path_for(a)
    summary = {'version': 4, 'now': int((now_dt - EPOCH).total_seconds())}

    if a.stage == 'export':
        con = open_db(dbp, a.work_dir)
        agg = aggregate(con, now_s, tz, folder_depth=a.folder_depth)
        summary['detail'] = export_details(con, a, tz, now_s, now_dt, agg['counts'], a.work_dir)
        with open(a.summary, 'w', encoding='utf-8') as f:
            json.dump(summary, f)
        return 0

    make = client_factory or make_client
    s3 = make(a)

    # ---------------- [1/4] listing ----------------
    out('')
    out("[1/4] Listing all versions in bucket '%s' ..." % a.bucket)
    reuse = False
    if a.resume and os.path.exists(dbp):
        con = open_db(dbp, a.work_dir)
        if (meta_get(con, 'listing_done') == '1' and meta_get(con, 'bucket') == a.bucket and meta_get(con, 'prefix', '') == a.prefix):
            reuse = True
            out('   Re-using the listing saved on %s UTC (%s versions + delete markers). Start a fresh run to list again.'
                % (meta_get(con, 'listing_utc'), '{:,}'.format(con.execute('SELECT COUNT(*) FROM v').fetchone()[0])))
        else:
            con.close()
    if not reuse:
        for suffix in ('', '-wal', '-shm'):
            try:
                os.remove(dbp + suffix)
            except OSError:
                pass
        # quick access check first, so a wrong key fails in seconds
        try:
            s3.list_object_versions(Bucket=a.bucket, MaxKeys=1, **({'Prefix': a.prefix} if a.prefix else {}))
        except Exception as e:           # noqa
            raise RuntimeError('Cannot list the bucket: ' + err_text(e))
        con = open_db(dbp, a.work_dir)
        con.close()
        run_listing(s3, a.bucket, a.prefix, dbp, a.work_dir, a.list_threads, parallel=(a.list_mode == 'parallel'))
        con = open_db(dbp, a.work_dir)
        n_total = con.execute('SELECT COUNT(*) FROM v').fetchone()[0]
        if n_total == 0:
            out('WARNING: No versions found. Check bucket name / endpoint / profile / prefix.')
            con.close()
            return 3
        prepare_after_listing(con)
        meta_set(con, 'bucket', a.bucket)
        meta_set(con, 'prefix', a.prefix)
        meta_set(con, 'listing_utc', _dt.datetime.now(UTC).strftime(FMT))
        meta_set(con, 'listing_done', '1')
        out('   Listing finished: %d entries.' % n_total)

    # ---------------- [2/4] retention ----------------
    if a.resume and a.import_checkpoint and os.path.exists(a.import_checkpoint):
        import_old_checkpoint(con, a.import_checkpoint)
    run_retention(con, s3, a.bucket, a.threads, a.chunk, a.resume)

    # ---------------- [3/4] cohorts, totals, exports ----------------
    out('')
    out('[3/4] Building report ...')
    with Heartbeat('classifying every version'):
        compute_lock_columns(con, now_s)
    with Heartbeat('computing retention cohorts and totals'):
        agg = aggregate(con, now_s, tz, folder_depth=a.folder_depth)
    summary.update(agg)
    summary['detail'] = export_details(con, a, tz, now_s, now_dt, agg['counts'], a.work_dir)
    summary['db'] = dbp
    with open(a.summary, 'w', encoding='utf-8') as f:
        json.dump(summary, f)
    con.close()
    out('   Collector finished.')
    return 0


if __name__ == '__main__':
    try:
        sys.exit(main())
    except SystemExit:
        raise
    except BaseException as e:      # noqa
        out('ERROR: ' + (str(e) or type(e).__name__))
        sys.exit(1)
'@

# UTC offsets of the chosen time zone (incl. daylight saving) as a small table the collector can use without any tz database
function Get-TzSegmentsText {
    param([System.TimeZoneInfo]$Zone)
    $epoch = [datetime]::new(1970, 1, 1, 0, 0, 0, [System.DateTimeKind]::Utc)
    $d     = [datetime]::new(2000, 1, 1, 0, 0, 0, [System.DateTimeKind]::Utc)
    $end   = [datetime]::new(2050, 1, 1, 0, 0, 0, [System.DateTimeKind]::Utc)
    $prev  = [int]$Zone.GetUtcOffset($d).TotalSeconds
    $parts = [System.Collections.Generic.List[string]]::new()
    $parts.Add(('[-10000000000,{0}]' -f $prev))
    while ($d -lt $end) {
        $n   = $d.AddDays(1)
        $off = [int]$Zone.GetUtcOffset($n).TotalSeconds
        if ($off -ne $prev) {
            $lo = $d; $hi = $n
            while (($hi - $lo).TotalMinutes -gt 1) {
                $mid = $lo.AddMinutes([math]::Floor(($hi - $lo).TotalMinutes / 2))
                if ([int]$Zone.GetUtcOffset($mid).TotalSeconds -eq $prev) { $lo = $mid } else { $hi = $mid }
            }
            $parts.Add(('[{0},{1}]' -f [int64](($hi - $epoch).TotalSeconds), $off))
            $prev = $off
        }
        $d = $n
    }
    return '[' + ($parts -join ',') + ']'
}

$workDir = Join-Path $OutputDir ("_wasabi_work_{0}" -f $stamp)
New-Item -ItemType Directory -Path $workDir -Force | Out-Null
$utf8 = [System.Text.UTF8Encoding]::new($false)
$pyFile = Join-Path $workDir 'wasabi_collect.py'
$tzFile = Join-Path $workDir 'tz.json'
$summaryFile = Join-Path $workDir 'summary.json'
[System.IO.File]::WriteAllText($pyFile, $collectorSource, $utf8)
[System.IO.File]::WriteAllText($tzFile, (Get-TzSegmentsText $tz), $utf8)

# credentials go to the collector through environment variables (never on the command line)
$useProfile = $false
$envAk = $null; $envSk = $null; $envTok = $null
try {
    $ic = $cred.GetCredentials()
    $envAk = $ic.AccessKey; $envSk = $ic.SecretKey
    if ($ic.UseToken) { $envTok = $ic.Token }
} catch { $useProfile = $true }

function Invoke-Collector {
    param([string[]]$ExtraArgs = @(), [string]$SummaryPath)
    $argv = @('-u', $pyFile,
        '--bucket', $Bucket, '--endpoint', $Endpoint, '--region', $Region,
        '--out-dir', $OutputDir, '--work-dir', $workDir, '--summary', $SummaryPath, '--tz-file', $tzFile,
        '--now', $nowUtc.ToString('yyyy-MM-dd HH:mm:ss', $inv), '--stamp', $stamp,
        '--threads', [string]$Threads, '--list-threads', [string]$ListThreads, '--list-mode', $ListMode.ToLower(),
        '--chunk', [string]$ChunkSize, '--excel-detail', $ExcelDetail, '--max-rows', [string]$MaxRowsPerSheet,
        '--folder-depth', [string]$FolderDepth, "--prefix=$Prefix")
    if ($useProfile)        { $argv += "--profile=$Profile" }
    if ($AnonymizeKeys)     { $argv += '--anonymize-keys' }
    if ($Resume)            { $argv += '--resume'; if (Test-Path $ckptFile) { $argv += "--import-checkpoint=$ckptFile" } }
    if ($haveExcel)         { $argv += '--have-excel' }
    if ($ExportCsv)         { $argv += '--export-csv' }
    $argv += $ExtraArgs

    $names = 'WRR_PY_AK', 'WRR_PY_SK', 'WRR_PY_TOKEN', 'PYTHONUNBUFFERED', 'PYTHONIOENCODING', 'PYTHONUTF8', 'TMP', 'TEMP'
    $saved = @{}
    foreach ($n in $names) { $saved[$n] = [Environment]::GetEnvironmentVariable($n, 'Process') }
    try {
        [Environment]::SetEnvironmentVariable('WRR_PY_AK', $envAk, 'Process')
        [Environment]::SetEnvironmentVariable('WRR_PY_SK', $envSk, 'Process')
        [Environment]::SetEnvironmentVariable('WRR_PY_TOKEN', $envTok, 'Process')
        [Environment]::SetEnvironmentVariable('PYTHONUNBUFFERED', '1', 'Process')
        [Environment]::SetEnvironmentVariable('PYTHONIOENCODING', 'utf-8', 'Process')
        [Environment]::SetEnvironmentVariable('PYTHONUTF8', '1', 'Process')
        [Environment]::SetEnvironmentVariable('TMP', $workDir, 'Process')       # SQLite temp files go to the (big) output drive
        [Environment]::SetEnvironmentVariable('TEMP', $workDir, 'Process')
        & $script:PyExe @argv 2>&1 | ForEach-Object { Write-Host ([string]$_) }
        return $LASTEXITCODE
    } finally {
        foreach ($n in $names) { [Environment]::SetEnvironmentVariable($n, $saved[$n], 'Process') }
    }
}

$rc = Invoke-Collector -SummaryPath $summaryFile
if ($rc -eq 3) {
    Write-Warning "No versions found. Check bucket name / endpoint / profile / prefix."
    Remove-Item -Path $workDir -Recurse -Force -ErrorAction SilentlyContinue
    return
}
if ($rc -ne 0 -or -not (Test-Path $summaryFile)) {
    throw "The collector stopped (exit code $rc) - see the messages above. Progress is saved: run again with Resume to continue."
}
$Rpt = Get-Content -Path $summaryFile -Raw -Encoding UTF8 | ConvertFrom-Json

function ConvertFrom-Epoch($e) { if ($null -eq $e) { return $null }; return [System.DateTimeOffset]::FromUnixTimeSeconds([int64]$e).UtcDateTime }
function Remove-Tag($t) { if ($null -eq $t) { return '' }; $x = [string]$t; if ($x.StartsWith('s:')) { return $x.Substring(2) }; return $x }

# ---- Retention Cohort summary (vendor-neutral, pure S3 metadata) ----
$cohortRows = [System.Collections.Generic.List[object]]::new()
foreach ($c in @($Rpt.cohorts)) {
    $wDate = Remove-Tag $c.write_date
    $eDate = Remove-Tag $c.expiry_date
    $mode  = Remove-Tag $c.mode
    $state = Remove-Tag $c.state
    $daysLeft = $null
    if ($eDate -match '^\d{4}-\d{2}-\d{2}$') {
        try {
            $ed = [datetime]::ParseExact($eDate, 'yyyy-MM-dd', $inv)
            $dl = [math]::Round(($ed - $todayLocal).TotalDays, 0)
            if ($dl -ge 0) { $daysLeft = $dl }
        } catch { }
    }
    $cohortRows.Add([pscustomobject]@{
        WriteDate  = $wDate
        Mode       = $(if ($mode) { $mode } else { '(none)' })
        ExpiryDate = $(if ($eDate) { $eDate } else { '-' })
        State      = $state
        Versions   = [int64]$c.versions
        TotalB     = [int64]$c.total_b
        LiveB      = [int64]$c.live_b
        DelOldB    = [int64]$c.del_old_b
        DaysLeft   = $daysLeft
    })
}

$chTotal       = $cohortRows.Count
$chLockedRows  = @($cohortRows | Where-Object { $_.State -like 'Locked*' })
$chLocked      = $chLockedRows.Count
$chOther       = $chTotal - $chLocked
$chNextRow     = $chLockedRows | Where-Object { $_.ExpiryDate -match '^\d{4}-\d{2}-\d{2}$' } | Sort-Object ExpiryDate | Select-Object -First 1
$chNextTxt     = if ($chNextRow) { $chNextRow.ExpiryDate } else { 'None active' }
$chNextSub     = if ($chNextRow -and $null -ne $chNextRow.DaysLeft) { "in $($chNextRow.DaysLeft) days" } else { 'no time-based locks' }

# ---------- Step 4: analyse + write the Excel report (nothing is printed to the console) ----------
Write-Host "`n[4/4] Creating the Excel report ..." -ForegroundColor Cyan

# ---- 4a. Totals (computed by the collector in SQL; nothing is held in memory here) ----
# status index: 0 = Active, 1 = Deleted, 2 = Old version (noncurrent)
# lock index  : 0 = Locked, 1 = Expired, 2 = No retention, 3 = Unknown (could not be read)
$mxB = [int64[,]]::new(3, 4)
$mxV = [int64[,]]::new(3, 4)
for ($a = 0; $a -lt 3; $a++) {
    for ($c = 0; $c -lt 4; $c++) { $mxB[$a, $c] = [int64]$Rpt.mxB[$a][$c]; $mxV[$a, $c] = [int64]$Rpt.mxV[$a][$c] }
}
$folders  = [System.Collections.Generic.Dictionary[string, long[]]]::new()   # the 15 largest: 0 ver,1 total,2 live,3 del-locked,4 del-free
foreach ($f in @($Rpt.folders_top)) { $folders[(Remove-Tag $f[0])] = [long[]]@([long]$f[1], [long]$f[2], [long]$f[3], [long]$f[4], [long]$f[5]) }
$restCount = [int]$Rpt.folders_rest_count
$restSums  = @($Rpt.folders_rest_sums)
$tlDel    = [System.Collections.Generic.Dictionary[string, long]]::new()     # day -> bytes of deleted/old data whose lock ends
$tlAct    = [System.Collections.Generic.Dictionary[string, long]]::new()     # day -> bytes of live data whose lock ends
foreach ($p in @($Rpt.tl_del)) { $tlDel[(Remove-Tag $p[0])] = [long]$p[1] }
foreach ($p in @($Rpt.tl_act)) { $tlAct[(Remove-Tag $p[0])] = [long]$p[1] }
$modesSet = [System.Collections.Generic.HashSet[string]]::new()
foreach ($m in @($Rpt.modes)) { [void]$modesSet.Add([string]$m) }
$legalDelBytes = [int64]$Rpt.legal_del_bytes
$errors = [int]$Rpt.counts.errors

function Sum-Cells($matrix, [int[]]$st, [int[]]$lk) {
    $s = [int64]0
    foreach ($a in $st) { foreach ($c in $lk) { $s += $matrix[$a, $c] } }
    return $s
}

$totB     = Sum-Cells $mxB @(0,1,2) @(0,1,2,3)
$totV     = Sum-Cells $mxV @(0,1,2) @(0,1,2,3)
$actB     = Sum-Cells $mxB @(0)     @(0,1,2,3)
$actV     = Sum-Cells $mxV @(0)     @(0,1,2,3)
$delOldB  = Sum-Cells $mxB @(1,2)   @(0,1,2,3)
$delOldV  = Sum-Cells $mxV @(1,2)   @(0,1,2,3)
$lockedB  = Sum-Cells $mxB @(1,2)   @(0)
$lockedV  = Sum-Cells $mxV @(1,2)   @(0)
$freeB    = Sum-Cells $mxB @(1,2)   @(1,2)
$freeV    = Sum-Cells $mxV @(1,2)   @(1,2)
$unkB     = Sum-Cells $mxB @(1,2)   @(3)
$unkV     = Sum-Cells $mxV @(1,2)   @(3)

function ToGB([double]$bytes) { return [math]::Round($bytes / 1GB, 4) }
function Frac([double]$a, [double]$b) { if ($b -gt 0) { return $a / $b } else { return 0.0 } }

$todayLocal = [System.TimeZoneInfo]::ConvertTimeFromUtc($nowUtc, $tz).Date
$nowLocalTxt = [System.TimeZoneInfo]::ConvertTimeFromUtc($nowUtc, $tz).ToString('yyyy-MM-dd HH:mm', $inv)

# ---- Timeline buckets (daily if the lock dates span <= 92 days, otherwise monthly) ----
$allDays = @(@($tlDel.Keys) + @($tlAct.Keys) | Sort-Object -Unique)
$buckets = [System.Collections.Generic.List[object]]::new()   # @{ Key; Label; Del; Act }
$lastFreeDate = $null     # date the last lock on deleted/old data ends
$timelineMode = 'none'
if ($allDays.Count -gt 0) {
    $maxDay = [datetime]::ParseExact($allDays[-1], 'yyyy-MM-dd', $inv)
    $span   = [int]($maxDay - $todayLocal).TotalDays
    if ($span -lt 0) { $span = 0 }
    $monthly = ($span -gt 92)
    $timelineMode = if ($monthly) { 'monthly' } else { 'daily' }

    $bDel = @{}; $bAct = @{}
    foreach ($kv in $tlDel.GetEnumerator()) { $bk = if ($monthly) { $kv.Key.Substring(0,7) } else { $kv.Key }; $bDel[$bk] = [int64]$bDel[$bk] + $kv.Value }
    foreach ($kv in $tlAct.GetEnumerator()) { $bk = if ($monthly) { $kv.Key.Substring(0,7) } else { $kv.Key }; $bAct[$bk] = [int64]$bAct[$bk] + $kv.Value }

    if ($monthly) {
        $d = [datetime]::new($todayLocal.Year, $todayLocal.Month, 1)
        $endM = [datetime]::new($maxDay.Year, $maxDay.Month, 1)
        while ($d -le $endM) {
            $key = $d.ToString('yyyy-MM', $inv)
            $buckets.Add([pscustomobject]@{ Key = $key; Label = $d.ToString('MMM yyyy', $inv); Del = [int64]$bDel[$key]; Act = [int64]$bAct[$key] })
            $d = $d.AddMonths(1)
        }
    } else {
        for ($i = 0; $i -le $span; $i++) {
            $d = $todayLocal.AddDays($i)
            $key = $d.ToString('yyyy-MM-dd', $inv)
            $buckets.Add([pscustomobject]@{ Key = $key; Label = $d.ToString('dd MMM yyyy', $inv); Del = [int64]$bDel[$key]; Act = [int64]$bAct[$key] })
        }
    }
    if ($tlDel.Count -gt 0) { $lastFreeDate = [datetime]::ParseExact(@(@($tlDel.Keys) | Sort-Object)[-1], 'yyyy-MM-dd', $inv) }
}

# ---- 4b. Excel helper functions ----
function Format-Range {
    param(
        $Range,
        [switch]$Bold, [switch]$Italic, [switch]$Wrap, [switch]$Border,
        [double]$Size = 0, $Fg = $null, $Bg = $null,
        [string]$H = '', [string]$V = '', [string]$Fmt = ''
    )
    $st = $Range.Style
    if ($Bold)   { $st.Font.Bold = $true }
    if ($Italic) { $st.Font.Italic = $true }
    if ($Size -gt 0) { $st.Font.Size = $Size }
    if ($null -ne $Fg) { $st.Font.Color.SetColor($Fg) }
    if ($null -ne $Bg) { $st.Fill.PatternType = 'Solid'; $st.Fill.BackgroundColor.SetColor($Bg) }
    if ($H) { $st.HorizontalAlignment = $H }
    if ($V) { $st.VerticalAlignment = $V }
    if ($Wrap) { $st.WrapText = $true }
    if ($Fmt)  { $st.Numberformat.Format = $Fmt }
    if ($Border) {
        foreach ($side in 'Top','Bottom','Left','Right') {
            $st.Border.$side.Style = 'Thin'
            $st.Border.$side.Color.SetColor($cGrid)
        }
    }
}

function Set-Merged {
    param($ws, [int]$R1, [int]$C1, [int]$R2, [int]$C2, $Value, [hashtable]$Style = @{})
    $rng = $ws.Cells[$R1, $C1, $R2, $C2]
    $rng.Merge = $true
    $ws.Cells[$R1, $C1].Value = $Value
    Format-Range -Range $rng @Style
}

function Add-Banner {
    param($ws, [string]$Text, [int]$LastCol, [string]$SubText = '')
    Set-Merged $ws 1 2 1 $LastCol $Text @{ Bold = $true; Size = 18; Fg = $cWhite; Bg = $cNavy; V = 'Center'; H = 'Left' }
    $ws.Row(1).Height = 34
    if ($SubText) {
        Set-Merged $ws 2 2 2 $LastCol $SubText @{ Italic = $true; Size = 9; Fg = $cGreyText; V = 'Center' }
    }
}

function Add-SectionHeader {
    param($ws, [int]$Row, [string]$Text, [int]$LastCol)
    Set-Merged $ws $Row 2 $Row $LastCol $Text @{ Bold = $true; Size = 12; Fg = $cWhite; Bg = $cBlue; V = 'Center' }
    $ws.Row($Row).Height = 22
}

function Add-Card {
    param($ws, [int]$Row, [int]$C1, [int]$C2, [string]$Label, $Value, [string]$Fmt, [string]$Sub, $Accent)
    foreach ($rr in @($Row, ($Row + 1), ($Row + 2))) { $ws.Cells[$rr, $C1, $rr, $C2].Merge = $true }
    Format-Range -Range $ws.Cells[$Row, $C1, ($Row + 2), $C2] -Bg $cCard -H 'Center' -V 'Center'
    $top = $ws.Cells[$Row, $C1, $Row, $C2]
    $top.Style.Border.Top.Style = 'Thick'
    $top.Style.Border.Top.Color.SetColor($Accent)

    $ws.Cells[$Row, $C1].Value = $Label
    Format-Range -Range $ws.Cells[$Row, $C1, $Row, $C2] -Bold -Size 9 -Fg $cGreyText -Wrap

    if ($Value -is [string] -and $Value.StartsWith('=')) { $ws.Cells[($Row + 1), $C1].Formula = $Value.Substring(1) }
    else { $ws.Cells[($Row + 1), $C1].Value = $Value }
    Format-Range -Range $ws.Cells[($Row + 1), $C1, ($Row + 1), $C2] -Bold -Size 20 -Fg $Accent -Fmt $Fmt

    $ws.Cells[($Row + 2), $C1].Value = $Sub
    Format-Range -Range $ws.Cells[($Row + 2), $C1, ($Row + 2), $C2] -Italic -Size 9 -Fg $cGreyText -Wrap

    $ws.Row($Row).Height = 22
    $ws.Row($Row + 1).Height = 36
    $ws.Row($Row + 2).Height = 26
}

# Writes a small table. $Data = list of arrays. Returns the last row used.
function Write-DataTable {
    param($ws, [int]$Row, [int]$Col, [string[]]$Headers, [object[]]$Data, [string[]]$Formats, [switch]$TotalRow)
    for ($j = 0; $j -lt $Headers.Count; $j++) { $ws.Cells[$Row, ($Col + $j)].Value = $Headers[$j] }
    $hdr = $ws.Cells[$Row, $Col, $Row, ($Col + $Headers.Count - 1)]
    Format-Range -Range $hdr -Bold -Fg $cWhite -Bg $cNavy -Wrap -H 'Center' -V 'Center' -Border
    $ws.Row($Row).Height = 32

    for ($i = 0; $i -lt $Data.Count; $i++) {
        for ($j = 0; $j -lt $Headers.Count; $j++) {
            $cell = $ws.Cells[($Row + 1 + $i), ($Col + $j)]
            if ($null -ne $Data[$i][$j]) { $cell.Value = $Data[$i][$j] }
            if ($Formats[$j]) { $cell.Style.Numberformat.Format = $Formats[$j] }
        }
    }
    $last = $Row + $Data.Count
    $body = $ws.Cells[($Row + 1), $Col, $last, ($Col + $Headers.Count - 1)]
    Format-Range -Range $body -Border
    if ($TotalRow -and $Data.Count -gt 0) {
        Format-Range -Range $ws.Cells[$last, $Col, $last, ($Col + $Headers.Count - 1)] -Bold -Bg $cCard -Border
    }
    return $last
}

function New-XlChart {
    param($ws, [string]$Name, [string]$Type, [string]$Title, [int]$Row, [int]$Col, [int]$W, [int]$H)
    $ch = $ws.Drawings.AddChart($Name, [OfficeOpenXml.Drawing.Chart.eChartType]$Type)
    $ch.Title.Text = $Title
    try { $ch.Title.Font.Size = 12; $ch.Title.Font.Bold = $true } catch { }
    $ch.SetPosition(($Row - 1), 0, ($Col - 1), 10)
    $ch.SetSize($W, $H)
    return $ch
}

function Add-Series {
    param($ch, $ws, [int]$R1, [int]$R2, [int]$ValueCol, [int]$LabelCol, [string]$Header)
    $valRange = $ws.Cells[$R1, $ValueCol, $R2, $ValueCol]
    $lblRange = $ws.Cells[$R1, $LabelCol, $R2, $LabelCol]
    $s = $ch.Series.Add($valRange, $lblRange)
    if ($Header) { $s.Header = $Header }
    return $s
}

function Add-NoteBox {
    param($ws, [int]$Row, [int]$C1, [int]$C2, [string]$Text, [int]$Lines = 8)
    Set-Merged $ws $Row $C1 $Row $C2 'What this means (plain English)' @{ Bold = $true; Fg = $cNavy; Bg = $cNote; V = 'Center' }
    Set-Merged $ws ($Row + 1) $C1 ($Row + $Lines) $C2 $Text @{ Wrap = $true; Bg = $cNote; V = 'Top'; H = 'Left' }
}

# Plain-English number formatting
function N2($x) { return ([double]$x).ToString('N2', $inv) }
function N0($x) { return ([double]$x).ToString('N0', $inv) }
function Pc($a, $b) { if ($b -gt 0) { return (([double]$a / [double]$b)).ToString('P1', $inv) } else { return '0.0%' } }

# ---- 4c. Build the workbook ----
$xlsxOk  = $false
$needCsv = (-not $haveExcel) -or $ExportCsv
$pkg     = $null

# ---- Decide which detail rows go into the workbook (Excel allows ~1,048,575 rows per sheet) ----
$dmCount         = [int64]$Rpt.counts.delete_markers
$detailTotal    = [int64]$Rpt.detail.rows_total
$detailExcelCnt = [int64]$Rpt.detail.rows_excel
$detailDropped  = [string]$Rpt.detail.dropped
$detailParts    = @($Rpt.detail.parts)
$needCsv        = [bool]$Rpt.detail.need_csv
$detailSheets   = $detailParts.Count
if ($detailSheets -gt 3) { Write-Warning "The detail rows need $detailSheets Excel sheets - the workbook will be very large and slow to open. Consider -ExcelDetail None (the CSV has everything)." }
Write-Host ("   Detail rows: {0:N0} in total, {1:N0} go to the workbook ({2} sheet(s)), {3:N0} delete markers." -f $detailTotal, $detailExcelCnt, $detailSheets, $dmCount)

if ($haveExcel) {
    try {
        Add-Type -AssemblyName System.Drawing -ErrorAction SilentlyContinue
        $cNavy     = [System.Drawing.Color]::FromArgb(31, 56, 100)
        $cBlue     = [System.Drawing.Color]::FromArgb(46, 117, 182)
        $cGreen    = [System.Drawing.Color]::FromArgb(56, 118, 29)
        $cRed      = [System.Drawing.Color]::FromArgb(192, 57, 43)
        $cOrange   = [System.Drawing.Color]::FromArgb(214, 112, 20)
        $cWhite    = [System.Drawing.Color]::White
        $cCard     = [System.Drawing.Color]::FromArgb(242, 245, 250)
        $cNote     = [System.Drawing.Color]::FromArgb(255, 249, 230)
        $cGrid     = [System.Drawing.Color]::FromArgb(200, 205, 214)
        $cGreyText = [System.Drawing.Color]::FromArgb(89, 89, 89)
        $cInput    = [System.Drawing.Color]::FromArgb(255, 255, 153)
        $cInputTxt = [System.Drawing.Color]::FromArgb(0, 0, 255)

        $pkg = [OfficeOpenXml.ExcelPackage]::new()
        $wb  = $pkg.Workbook

        # ================= Sheet 1: Dashboard =================
        $ws = $wb.Worksheets.Add('Dashboard')
        $ws.View.ShowGridLines = $false
        $ws.TabColor = $cNavy
        $ws.Cells.Style.Font.Name = 'Arial'
        $ws.Cells.Style.Font.Size = 10
        $ws.Column(1).Width = 2
        $ws.Column(2).Width = 32
        foreach ($c in 3..12) { $ws.Column($c).Width = 13 }
        $ws.Column(13).Width = 2
        $dashLast = 12   # last used column

        $sub = "Created {0} ({1})   |   Bucket: {2}   |   Prefix scanned: {3}   |   Sizes are in GB (1 GB = 1,073,741,824 bytes)" -f `
               $nowLocalTxt, $TimeZoneId, $Bucket, ($(if ($Prefix) { $Prefix } else { 'whole bucket' }))
        Add-Banner $ws "Wasabi Bucket Retention Report  |  $Bucket" $dashLast $sub

        # ---- KPI cards (storage + retention cohorts - no cost figures on the Dashboard) ----
        Add-Card $ws 4 2 3  'TOTAL STORED (all versions)'       (ToGB $totB)    '#,##0.00 "GB"' ("{0} versions in the bucket" -f (N0 $totV)) $cBlue
        Add-Card $ws 4 4 6  'LIVE FILES (what you can see)'     (ToGB $actB)    '#,##0.00 "GB"' ("{0} files - {1} of total" -f (N0 $actV), (Pc $actB $totB)) $cGreen
        Add-Card $ws 4 7 9  'DELETED / OLD DATA STILL STORED'   (ToGB $delOldB) '#,##0.00 "GB"' ("{0} versions - {1} of total" -f (N0 $delOldV), (Pc $delOldB $totB)) $cRed
        $chSubA = if ($chTotal -gt 0) { "of {0} cohorts (see 'Retention Cohorts')" -f $chTotal } else { 'no cohorts found' }
        Add-Card $ws 4 10 12 'LOCKED COHORTS'                   $chLocked       '#,##0' $chSubA $cBlue

        Add-Card $ws 8 2 3  'STILL LOCKED (cannot delete yet)' (ToGB $lockedB) '#,##0.00 "GB"' ("{0} versions waiting for their lock to end" -f (N0 $lockedV)) $cOrange
        Add-Card $ws 8 4 6  'FREE TO DELETE RIGHT NOW'         (ToGB $freeB)   '#,##0.00 "GB"' ("{0} versions - lock ended or never locked" -f (N0 $freeV)) $cGreen
        $lastTxt = 'Nothing locked'
        $lastSub = ''
        if ($lastFreeDate) {
            $dl = [int][math]::Ceiling(($lastFreeDate - $todayLocal).TotalDays)
            $lastTxt = $lastFreeDate.ToString('dd MMM yyyy', $inv)
            $lastSub = if ($dl -gt 0) { "in about $dl days" } elseif ($dl -eq 0) { 'today' } else { 'already passed' }
        }
        Add-Card $ws 8 7 9  'LAST LOCK ON DELETED DATA ENDS'   $lastTxt '@' $lastSub $cBlue
        Add-Card $ws 8 10 12 'NEXT COHORT EXPIRY'               $chNextTxt '@' $chNextSub $cOrange

        # ---- Plain-English summary ----
        Add-SectionHeader $ws 12 'In plain English - the key findings' $dashLast
        $bul = [System.Collections.Generic.List[string]]::new()
        $bul.Add(("Your bucket stores {0} GB in total across {1} versions. Only {2} GB ({3}) of that is live files that you can see and use today." -f (N2 (ToGB $totB)), (N0 $totV), (N2 (ToGB $actB)), (Pc $actB $totB)))
        if ($dmCount -gt 0) {
            $bul.Add(("The bucket also holds {0} delete markers (0-byte placeholders left behind when files were deleted). They use no storage space, but they make up {1} of all {2} entries in the bucket." -f (N0 $dmCount), (Pc $dmCount $detailTotal), (N0 $detailTotal)))
        }
        if ($detailExcelCnt -lt $detailTotal) {
            $bul.Add(("The complete per-version list has {0} rows, more than one Excel sheet can hold, so the workbook's detail sheet leaves out {1}. Every row is in the CSV file written next to this workbook. All numbers on this Dashboard include every row." -f (N0 $detailTotal), $detailDropped))
        }
        if ($delOldB -gt 0) {
            $bul.Add(("The other {0} GB ({1}) is hidden history: files that were deleted or overwritten. Wasabi keeps these copies because versioning / Object Lock is switched on, and they still take up storage space." -f (N2 (ToGB $delOldB)), (Pc $delOldB $totB)))
        }
        if ($lockedB -gt 0) {
            $modes = (@($modesSet) | Sort-Object) -join ' / '
            $expl = ''
            if ($modesSet.Contains('COMPLIANCE')) { $expl += ' COMPLIANCE lock means nobody - not even the account owner - can delete the data before its date. It is only a waiting period and unlocks by itself.' }
            if ($modesSet.Contains('GOVERNANCE')) { $expl += ' GOVERNANCE lock can only be removed early by users who have a special bypass permission.' }
            $bul.Add(("{0} GB ({1} versions) of that hidden history is still locked ({2}).{3}" -f (N2 (ToGB $lockedB)), (N0 $lockedV), $(if ($modes) { $modes } else { 'lock mode unknown' }), $expl))
        }
        if ($freeB -gt 0) {
            $bul.Add(("{0} GB ({1} versions) of hidden history is already free: its lock date has passed or it was never locked. It can be permanently deleted today to free up storage space." -f (N2 (ToGB $freeB)), (N0 $freeV)))
        } elseif ($delOldB -gt 0) {
            $bul.Add("None of the hidden history is free to delete yet - everything is still inside its lock period.")
        }
        if ($lastFreeDate) {
            $cav = ''
            if ($legalDelBytes -gt 0) { $cav = (" Note: {0} GB is under a Legal Hold, which has no end date and must be released manually." -f (N2 (ToGB $legalDelBytes))) }
            $bul.Add(("The last lock on deleted/old data ends on {0} ({1}). After that, all of it can be cleaned up.{2} See the 'Expiry Timeline' sheet for the day-by-day picture." -f $lastTxt, $lastSub, $cav))
        }
        if ($unkB -gt 0 -or $errors -gt 0) {
            $bul.Add(("WARNING: {0} versions could not be read from Wasabi (see the 'Error' column in 'Detail Data'). Their lock status is shown as Unknown. Re-run the script with -Resume to retry only those." -f (N0 $errors)))
        }
        if ($chTotal -gt 0) {
            $bul.Add(("{0} retention cohorts were identified from S3 metadata ({1} still locked, {2} expired or unlocked). The next cohort lock expires on {3} ({4}). See the 'Retention Cohorts' sheet for the breakdown by write date, lock mode, and expiry date." -f (N0 $chTotal), (N0 $chLocked), (N0 $chOther), $chNextTxt, $chNextSub))
        }
        $bul.Add("This report only READS information from Wasabi. It never deletes or changes anything.")

        $rr = 13
        foreach ($t in $bul) {
            Set-Merged $ws $rr 2 $rr $dashLast ([string][char]0x2022 + '  ' + $t) @{ Wrap = $true; V = 'Center'; H = 'Left' }
            $ws.Row($rr).Height = [math]::Max(20, 14 * [math]::Ceiling($t.Length / 150.0) + 6)
            $rr++
        }

        # ---- Block 1: storage by status (doughnut) ----
        $r0 = $rr + 1
        Add-SectionHeader $ws $r0 '1.  Where is my storage going?' $dashLast
        $tbl = [System.Collections.Generic.List[object]]::new()
        $tbl.Add(@('Live files (visible in the bucket)',       [int64]$actV,                              (ToGB (Sum-Cells $mxB @(0) @(0,1,2,3))), (Frac $actB $totB)))
        $tbl.Add(@('Deleted files (hidden by a delete marker)',[int64](Sum-Cells $mxV @(1) @(0,1,2,3)),   (ToGB (Sum-Cells $mxB @(1) @(0,1,2,3))), (Frac (Sum-Cells $mxB @(1) @(0,1,2,3)) $totB)))
        $tbl.Add(@('Old versions (overwritten by newer uploads)',[int64](Sum-Cells $mxV @(2) @(0,1,2,3)),(ToGB (Sum-Cells $mxB @(2) @(0,1,2,3))), (Frac (Sum-Cells $mxB @(2) @(0,1,2,3)) $totB)))
        $tbl.Add(@('TOTAL', [int64]$totV, (ToGB $totB), 1.0))
        $end = Write-DataTable $ws ($r0 + 1) 2 @('Type of data','Versions','Size (GB)','% of total') $tbl @('','#,##0','#,##0.00','0.0%') -TotalRow
        Add-NoteBox $ws ($end + 2) 2 5 ("When a file is deleted or overwritten while versioning is on, Wasabi does not throw the old copy away - it keeps it as a hidden version. Only the 'Live files' row is what people see when they browse the bucket. The other two rows are invisible history that still occupies storage space.`n`nIf the 'Live files' slice is tiny, almost all of your stored data is history, not for your working data.") 9
        $ch = New-XlChart $ws 'chStatus' 'Doughnut' 'Share of storage by type of data' ($r0 + 1) 7 590 340
        [void](Add-Series $ch $ws ($r0 + 2) ($r0 + 4) 4 2 'Size (GB)')
        try { $ch.DataLabel.ShowPercent = $true; $ch.DataLabel.ShowValue = $false } catch { }
        try { $ch.Legend.Position = 'Bottom' } catch { }

        # ---- Block 2: locked vs free (pie) ----
        $r0 = $r0 + 19
        Add-SectionHeader $ws $r0 '2.  Of the deleted / old data - how much can I get rid of?' $dashLast
        $tbl = [System.Collections.Generic.List[object]]::new()
        $tbl.Add(@('Still locked (cannot be deleted yet)',      [int64]$lockedV, (ToGB $lockedB), (Frac $lockedB $delOldB)))
        $tbl.Add(@('Free to delete now (lock ended / no lock)', [int64]$freeV,   (ToGB $freeB),   (Frac $freeB $delOldB)))
        if ($unkB -gt 0) { $tbl.Add(@('Unknown (could not be read)', [int64]$unkV, (ToGB $unkB), (Frac $unkB $delOldB))) }
        $tbl.Add(@('TOTAL deleted / old data', [int64]$delOldV, (ToGB $delOldB), $(if ($delOldB -gt 0) { 1.0 } else { 0.0 })))
        $end = Write-DataTable $ws ($r0 + 1) 2 @('Category','Versions','Size (GB)','% of deleted/old') $tbl @('','#,##0','#,##0.00','0.0%') -TotalRow
        Add-NoteBox $ws ($end + 2) 2 5 ("LOCKED means the 'retain until' date is still in the future, so the copy is protected and cannot be removed yet. Nothing is wrong - it simply has to wait.`n`nFREE TO DELETE means the lock date has passed (or there never was a lock). These copies only take up space: you can permanently delete them to free it. A lifecycle rule or a clean-up script can do this - this report does not delete anything.") 9
        $nSl = if ($unkB -gt 0) { 3 } else { 2 }
        $ch = New-XlChart $ws 'chLock' 'Pie' 'Deleted / old data: locked vs free to delete' ($r0 + 1) 7 590 340
        [void](Add-Series $ch $ws ($r0 + 2) ($r0 + 1 + $nSl) 4 2 'Size (GB)')
        try { $ch.DataLabel.ShowPercent = $true; $ch.DataLabel.ShowValue = $false } catch { }
        try { $ch.Legend.Position = 'Bottom' } catch { }

        # ---- Block 3: matrix (stacked column) ----
        $r0 = $r0 + 19
        Add-SectionHeader $ws $r0 '3.  The full picture - type of data x lock status (sizes in GB)' $dashLast
        $lockNames = @('Locked','Expired','No retention','Unknown')
        $useLock = @(0,1,2)
        if ((Sum-Cells $mxB @(0,1,2) @(3)) -gt 0) { $useLock += 3 }
        $stLabels = @('Live files','Deleted files','Old versions')
        $tbl = [System.Collections.Generic.List[object]]::new()
        for ($s = 0; $s -lt 3; $s++) {
            $line = @($stLabels[$s])
            foreach ($lk in $useLock) { $cellB = $mxB[$s, $lk]; $line += (ToGB $cellB) }
            $tbl.Add($line)
        }
        $hdrs = @('Type of data') + @($useLock | ForEach-Object { $lockNames[$_] })
        $fmts = @('') + @($useLock | ForEach-Object { '#,##0.00' })
        $end = Write-DataTable $ws ($r0 + 1) 2 $hdrs $tbl $fmts
        Add-NoteBox $ws ($end + 2) 2 6 ("Each bar is one type of data, split by lock status.`n`nLocked = lock date still in the future.  Expired = lock date has passed, safe to clean up.  No retention = was never locked.  Unknown = the script could not read it.`n`nA tall 'Locked' block on 'Deleted files' is storage you are paying for while it waits out its retention period.") 9
        $ch = New-XlChart $ws 'chMatrix' 'ColumnStacked' 'Storage (GB) by type of data and lock status' ($r0 + 1) 7 590 340
        $pos = 0
        foreach ($lk in $useLock) {
            [void](Add-Series $ch $ws ($r0 + 2) ($r0 + 4) (3 + $pos) 2 $lockNames[$lk])
            $pos++
        }
        try { $ch.YAxis.Title.Text = 'GB'; $ch.YAxis.Format = '#,##0' } catch { }
        try { $ch.Legend.Position = 'Bottom' } catch { }

        $foot = $r0 + 20
        Set-Merged $ws $foot 2 $foot $dashLast 'Generated by Get-WasabiRetentionReport.ps1 (read-only, vendor-neutral). Other sheets: Retention Cohorts, Expiry Timeline, Top Folders, Cost Estimate (optional), Guide & Glossary, Detail Data.' @{ Italic = $true; Size = 8; Fg = $cGreyText }

        # ================= Sheet 2: Retention Cohorts (vendor-neutral) =================
        $wn = $wb.Worksheets.Add('Retention Cohorts')
        $wn.View.ShowGridLines = $false
        $wn.TabColor = $cBlue
        $wn.Cells.Style.Font.Name = 'Arial'
        $wn.Cells.Style.Font.Size = 10
        $chW = @(2, 16, 14, 16, 20, 12, 16, 16, 16, 12, 3, 16, 16, 16)
        for ($c = 0; $c -lt $chW.Count; $c++) { $wn.Column($c + 1).Width = $chW[$c] }
        $chLast = 10
        Add-Banner $wn "Retention Cohorts  |  $Bucket" $chLast ("Grouped strictly by S3 metadata (LastModified date, LockMode, RetainUntilDate, LockState) - works with any backup tool.   Times are in {0}.   Report created {1}." -f $TimeZoneId, $nowLocalTxt)

        if ($chTotal -eq 0) {
            Set-Merged $wn 4 2 6 $chLast 'No object versions were found to group into retention cohorts.' @{ Wrap = $true; Bg = $cNote; V = 'Top'; H = 'Left' }
        } else {
            Add-Card $wn 4 2 3 'COHORTS FOUND'       $chTotal   '#,##0' 'unique write-date / lock / expiry groups' $cBlue
            Add-Card $wn 4 4 5 'LOCKED COHORTS'      $chLocked  '#,##0' 'retain-until in future or Legal Hold'     $cGreen
            Add-Card $wn 4 6 7 'EXPIRED / UNLOCKED'  $chOther   '#,##0' 'lock ended, no retention, or unknown'     $(if ($chOther -gt 0) { $cOrange } else { $cGreen })
            Add-Card $wn 4 8 10 'NEXT COHORT EXPIRY' $chNextTxt '@'     $chNextSub                                 $cOrange

            Add-SectionHeader $wn 8 'Cohorts by write date, lock mode, and expiry date  (newest first)' $chLast
            $tbl = [System.Collections.Generic.List[object]]::new()
            foreach ($x in $cohortRows) {
                $tbl.Add(@($x.WriteDate, $x.Mode, $x.ExpiryDate, $x.State, [int64]$x.Versions, (ToGB $x.TotalB), (ToGB $x.LiveB), (ToGB $x.DelOldB), $x.DaysLeft))
            }
            $hdrRow = 9
            $end = Write-DataTable $wn $hdrRow 2 @(
                'Write Date (local)', 'Lock Mode', 'Expiry Date (local)', 'Lock State',
                'Versions', 'Total (GB)', 'Live (GB)', 'Deleted / Old (GB)', 'Days Left'
            ) $tbl @('', '', '', '', '#,##0', '#,##0.00', '#,##0.00', '#,##0.00', '0')
            $wn.Row($hdrRow).Height = 36
            for ($q = $hdrRow + 1; $q -le $end; $q++) {
                $stv = [string]$wn.Cells[$q, 5].Value
                $col = if ($stv -like 'Locked*') { $cGreen } elseif ($stv -eq 'Expired') { $cOrange } elseif ($stv -eq 'Unknown') { $cRed } else { $cGreyText }
                $wn.Cells[$q, 5].Style.Font.Color.SetColor($col)
                $wn.Cells[$q, 5].Style.Font.Bold = $true
            }

            Add-NoteBox $wn ($end + 2) 2 $chLast "How to read this: each row represents objects written on the same day with the same Object Lock mode, expiry date, and lock status. Because this view uses only standard S3 API metadata (no vendor-specific manifest files), it works equally well for Veeam, Commvault, Rubrik, custom apps, and any other S3-compatible backup workload." 5

            # Daily write-date rollup chart (top 30 most recent dates)
            $daily = @($cohortRows | Group-Object WriteDate | Sort-Object Name | Select-Object -Last 30)
            if ($daily.Count -gt 0) {
                $drStart = $end + 8
                $wn.Cells[$drStart, 2].Value = 'Write Date'
                $wn.Cells[$drStart, 3].Value = 'Live (GB)'
                $wn.Cells[$drStart, 4].Value = 'Deleted / Old (GB)'
                $ri = $drStart + 1
                foreach ($dg in $daily) {
                    $lSum = 0L; $dSum = 0L
                    foreach ($row in $dg.Group) { $lSum += $row.LiveB; $dSum += $row.DelOldB }
                    $wn.Cells[$ri, 2].Value = $dg.Name
                    $wn.Cells[$ri, 3].Value = (ToGB $lSum)
                    $wn.Cells[$ri, 4].Value = (ToGB $dSum)
                    $wn.Cells[$ri, 3, $ri, 4].Style.Numberformat.Format = '#,##0.00'
                    $ri++
                }
                $chCoh = New-XlChart $wn 'chCohortDaily' 'ColumnStacked' 'Storage written per day - Live vs Deleted/Old (GB, up to 30 most recent dates)' $drStart 6 700 340
                [void](Add-Series $chCoh $wn ($drStart + 1) ($ri - 1) 3 2 'Live (GB)')
                [void](Add-Series $chCoh $wn ($drStart + 1) ($ri - 1) 4 2 'Deleted / Old (GB)')
                try { $chCoh.YAxis.Title.Text = 'GB'; $chCoh.YAxis.Format = '#,##0.00' } catch { }
                try { $chCoh.Legend.Position = 'Bottom' } catch { }
            }
        }

        # ================= Sheet 2: Expiry Timeline =================
        $wt = $wb.Worksheets.Add('Expiry Timeline')
        $wt.View.ShowGridLines = $false
        $wt.TabColor = $cOrange
        $wt.Cells.Style.Font.Name = 'Arial'
        $wt.Cells.Style.Font.Size = 10
        $wt.Column(1).Width = 2
        $wt.Column(2).Width = 24
        foreach ($c in 3..6) { $wt.Column($c).Width = 20 }
        $wt.Column(7).Width = 3
        Add-Banner $wt 'When does locked data become free?' 16 'Only data with a future retention date appears here (Legal Holds have no end date and are not included).'

        if ($buckets.Count -gt 0) {
            Set-Merged $wt 3 2 4 16 ("How to read this: every column shows how much data stops being locked on that {0}. Deleted / old data that becomes free can then be permanently deleted to free up space. Live files whose lock ends (second colour) stay in your bucket - the lock ending just means you could delete them yourself later. The area chart shows the running total of deleted/old data that is free to delete; when the line reaches the top (100%), everything deleted can be cleaned up. The first row, 'Today', is the amount that is already free right now." -f $(if ($timelineMode -eq 'monthly') { 'month' } else { 'day' })) @{ Wrap = $true; Bg = $cNote; V = 'Top'; H = 'Left' }
            $wt.Row(3).Height = 30; $wt.Row(4).Height = 30

            $tbl = [System.Collections.Generic.List[object]]::new()
            $running = [int64](Sum-Cells $mxB @(1,2) @(1,2))
            $tbl.Add(@('Today (already free)', 0.0, 0.0, (ToGB $running), (Frac $running $delOldB)))
            foreach ($b in $buckets) {
                $running += $b.Del
                $tbl.Add(@($b.Label, (ToGB $b.Del), (ToGB $b.Act), (ToGB $running), (Frac $running $delOldB)))
            }
            $hdrRow = 6
            $end = Write-DataTable $wt $hdrRow 2 @(
                $(if ($timelineMode -eq 'monthly') { 'Month' } else { 'Date the lock ends' }),
                'Deleted / old data that becomes free (GB)',
                'Live files whose lock ends (GB)',
                'Deleted / old data free to delete so far (GB, running total)',
                '% of all deleted / old data that is free') $tbl @('','#,##0.00','#,##0.00','#,##0.00','0.0%')
            $wt.Row($hdrRow).Height = 58
            $wt.Cells[($hdrRow + 1), 2, ($hdrRow + 1), 6].Style.Font.Bold = $true

            $first = $hdrRow + 2     # first real bucket row (skip the 'Today' row)
            $ch = New-XlChart $wt 'chTimeline' 'ColumnStacked' 'Data whose lock ends (GB)' $hdrRow 8 760 330
            [void](Add-Series $ch $wt $first $end 3 2 'Deleted / old data')
            [void](Add-Series $ch $wt $first $end 4 2 'Live files')
            try { $ch.YAxis.Title.Text = 'GB'; $ch.YAxis.Format = '#,##0' } catch { }
            try { $ch.Legend.Position = 'Bottom' } catch { }

            $ch2 = New-XlChart $wt 'chCum' 'Area' 'Deleted / old data that is free to delete (running total, GB)' ($hdrRow + 18) 8 760 330
            [void](Add-Series $ch2 $wt ($hdrRow + 1) $end 5 2 'Free to delete (GB)')
            try { $ch2.YAxis.Title.Text = 'GB'; $ch2.YAxis.Format = '#,##0' } catch { }
            try { $ch2.Legend.Remove() } catch { }
        } else {
            Set-Merged $wt 3 2 4 16 'No data is currently under a time-based lock, so there is no timeline to show.' @{ Wrap = $true; Bg = $cNote; V = 'Top' }
        }

        # ================= Sheet 3: Top Folders =================
        $wf = $wb.Worksheets.Add('Top Folders')
        $wf.View.ShowGridLines = $false
        $wf.TabColor = $cGreen
        $wf.Cells.Style.Font.Name = 'Arial'
        $wf.Cells.Style.Font.Size = 10
        $wf.Column(1).Width = 2
        $wf.Column(2).Width = 34
        foreach ($c in 3..9) { $wf.Column($c).Width = 17 }
        $wf.Column(10).Width = 3
        Add-Banner $wf 'Which folders hold the most data?' 19 ("Grouped by the first {0} path level(s) (set via -FolderDepth). The 15 largest prefixes are shown; the rest are grouped." -f $FolderDepth)
        Set-Merged $wf 3 2 4 18 'How to read this: each bar is one top-level folder, split into live files (green side of the story - your working data), deleted/old data that is still locked, and deleted/old data that is already free to delete. A folder with a large "free to delete" part is the best candidate for a clean-up.' @{ Wrap = $true; Bg = $cNote; V = 'Top'; H = 'Left' }
        $wf.Row(3).Height = 24; $wf.Row(4).Height = 24

        $fl = @($folders.GetEnumerator() | Sort-Object { $_.Value[1] } -Descending)
        $top = @($fl | Select-Object -First 15)
        $tbl = [System.Collections.Generic.List[object]]::new()
        foreach ($f in $top) {
            $v = $f.Value
            $tbl.Add(@($f.Key, [int64]$v[0], (ToGB $v[1]), (ToGB $v[2]), (ToGB $v[3]), (ToGB $v[4]), (Frac $v[1] $totB), (Frac $v[4] $v[1])))
        }
        if ($restCount -gt 0) {
            $sum = [long[]]::new(5)
            for ($q = 0; $q -lt 5; $q++) { $sum[$q] = [long]$restSums[$q] }
            $tbl.Add(@("All other folders ($restCount)", [int64]$sum[0], (ToGB $sum[1]), (ToGB $sum[2]), (ToGB $sum[3]), (ToGB $sum[4]), (Frac $sum[1] $totB), (Frac $sum[4] $sum[1])))
        }
        $hr = 6
        $end = Write-DataTable $wf $hr 2 @('Folder','Versions','Total size (GB)','Live files (GB)','Deleted/old - still locked (GB)','Deleted/old - free to delete (GB)','% of whole bucket','% reclaimable now') $tbl @('','#,##0','#,##0.00','#,##0.00','#,##0.00','#,##0.00','0.0%','0.0%')
        $wf.Row($hr).Height = 46
        $nChart = [math]::Min(15, $top.Count)
        $ch = New-XlChart $wf 'chFolders' 'BarStacked' 'Storage by folder (GB)' $hr 11 760 420
        [void](Add-Series $ch $wf ($hr + 1) ($hr + $nChart) 5 2 'Live files')
        [void](Add-Series $ch $wf ($hr + 1) ($hr + $nChart) 6 2 'Deleted/old - still locked')
        [void](Add-Series $ch $wf ($hr + 1) ($hr + $nChart) 7 2 'Deleted/old - free to delete')
        try { $ch.XAxis.Orientation = 'MaxMin' } catch { }
        try { $ch.YAxis.Title.Text = 'GB'; $ch.YAxis.Format = '#,##0' } catch { }
        try { $ch.Legend.Position = 'Bottom' } catch { }

        # ================= Sheet: Cost Estimate (optional, deliberately separate from the Dashboard) =================
        if (-not $NoCostSheet) {
            $wc = $wb.Worksheets.Add('Cost Estimate')
            $wc.View.ShowGridLines = $false
            $wc.TabColor = [System.Drawing.Color]::Goldenrod
            $wc.Cells.Style.Font.Name = 'Arial'
            $wc.Cells.Style.Font.Size = 10
            $wc.Column(1).Width = 2
            $wc.Column(2).Width = 46
            foreach ($c in 3..5) { $wc.Column($c).Width = 22 }
            $wc.Column(6).Width = 3
            Add-Banner $wc 'Storage cost estimate  (optional)' 5 'Kept on its own sheet on purpose: these are ESTIMATES based on a price you type in, not figures from your Wasabi invoice.'

            Set-Merged $wc 4 2 4 2 'Your price per TB per month in USD (edit the yellow cell) >>' @{ Italic = $true; Size = 9; Fg = $cGreyText; H = 'Right'; V = 'Center'; Wrap = $true }
            $wc.Cells[4, 3].Value = $PricePerTBMonth
            Format-Range -Range $wc.Cells[4, 3] -Bold -Fg $cInputTxt -Bg $cInput -Fmt '$#,##0.00' -H 'Center' -V 'Center' -Border
            Set-Merged $wc 4 4 4 5 '1 TB is treated as 1,024 GB. Enter your real contract rate.' @{ Italic = $true; Size = 8; Fg = $cGreyText; V = 'Center'; Wrap = $true }
            $wc.Row(4).Height = 28

            $tbl = [System.Collections.Generic.List[object]]::new()
            $tbl.Add(@('All stored data (every version)',            (ToGB $totB),    $null, $null))
            $tbl.Add(@('Live files (what you can see)',              (ToGB $actB),    $null, $null))
            $tbl.Add(@('Deleted / old data still stored',            (ToGB $delOldB), $null, $null))
            $tbl.Add(@('   of which still locked (cannot delete)',   (ToGB $lockedB), $null, $null))
            $tbl.Add(@('   of which free to delete now',             (ToGB $freeB),   $null, $null))
            $end = Write-DataTable $wc 6 2 @('Data', 'Size (GB)', 'Size (TB)', 'Est. cost per month (USD)') $tbl @('', '#,##0.00', '#,##0.0000', '$#,##0.00')
            for ($q = 7; $q -le $end; $q++) {
                $wc.Cells[$q, 4].Formula = "C$q/1024"
                $wc.Cells[$q, 5].Formula = "ROUND(D$q*`$C`$4,2)"
            }
            $wc.Cells[7, 2, 7, 5].Style.Font.Bold = $true
            Add-NoteBox $wc ($end + 2) 2 5 ("Cost = GB / 1,024 x the price in the yellow cell. The 'free to delete now' row is the monthly amount that would no longer be stored if that data were permanently removed.`n`nThis is only an estimate. Wasabi may apply rules such as a minimum storage duration or a minimum monthly charge, so always compare with your Wasabi invoice and plan terms.") 6
        }

        # ================= Sheet 4: Guide & Glossary =================
        $wg = $wb.Worksheets.Add('Guide & Glossary')
        $wg.View.ShowGridLines = $false
        $wg.TabColor = [System.Drawing.Color]::Gray
        $wg.Cells.Style.Font.Name = 'Arial'
        $wg.Cells.Style.Font.Size = 10
        $wg.Column(1).Width = 2
        $wg.Column(2).Width = 34
        $wg.Column(3).Width = 110
        Add-Banner $wg 'Guide & Glossary - what everything means' 3

        $gRow = 3
        $sheetGuide = @(
            @('Dashboard',        'Key numbers, the plain-English findings and three overview charts. Start here.'),
            @('Retention Cohorts','Vendor-neutral grouping of object versions by write date (LastModified), lock mode, expiry date (RetainUntilDate), and lock status. Works with any S3/Wasabi workload without reading vendor manifest files.'),
            @('Expiry Timeline',  'Day-by-day (or month-by-month) view of when locked data becomes free to delete, with charts.'),
            @('Top Folders',      'Which top-level folders use the most space and how much of it is deleted/old data.'),
            @('Guide & Glossary', 'This sheet.'),
            @('Detail Data',      'One row per stored version of every object. Use the filter arrows to search, sort or filter (for example LockState = Locked).')
        )
        if (-not $NoCostSheet) { $sheetGuide += ,@('Cost Estimate', 'Optional, kept apart from the Dashboard: monthly storage cost estimate from a price you enter (yellow cell).') }
        $glossary = @(
            @('Version',                 'Every time a file is uploaded with the same name, Wasabi stores it as a new "version" instead of replacing the old one. One file can therefore have many versions, and every version takes up space.'),
            @('Live file (Active)',      'The newest version of a file that has not been deleted - this is what you see when you browse the bucket.'),
            @('Delete marker',           'A tiny placeholder Wasabi adds when you delete a file in a versioned bucket. It hides the file but does NOT remove the older copies underneath. Delete markers take no space and are not counted in the sizes.'),
            @('Deleted file',            'A file whose newest entry is a delete marker. It looks gone, but its stored copies are still there until they are permanently removed.'),
            @('Old version (Noncurrent)','A previous version of a file that was later overwritten by a newer upload.'),
            @('Object Lock / Retention', 'A safety feature that stops a version from being deleted or changed until a chosen date (the "retain until" date). Used for ransomware protection and compliance.'),
            @('COMPLIANCE mode',         'Strictest lock. Nobody - not even the account owner - can delete the version or shorten the date before it expires. It unlocks by itself.'),
            @('GOVERNANCE mode',         'Softer lock. Users with a special bypass permission can still remove it early.'),
            @('Legal Hold',              'A lock with no end date. It stays until someone releases it manually.'),
            @('Locked',                  'Retain-until date is in the future (or a Legal Hold is on). The version cannot be deleted yet.'),
            @('Expired',                 'The lock date has passed. The version can now be deleted.'),
            @('No retention',            'This version never had a lock.'),
            @('Unknown / ERROR',         'The script could not read this version''s lock information (network or permission problem). Re-run with -Resume to retry.'),
            @('Free to delete (purgeable)','Deleted or old data whose lock has expired or never existed. Removing it permanently frees up storage space. This report never deletes anything.'),
            @('Why am I still paying for deleted files?','Deleting a file in a versioned bucket only adds a delete marker. The real data stays until each version is permanently deleted, and locked versions cannot be permanently deleted until their date. Until then it still counts as stored data.'),
            @('GB',                      'Gigabytes, calculated as bytes / 1,073,741,824. Totals can differ slightly from other tools because of rounding.'),
            @('Retention cohort',        'A group of object versions that share the same write date (local), Object Lock mode, retain-until expiry date, and lock status. Calculated purely from standard S3 API metadata.'),
            @('Folder depth',            'The number of "/" path segments used to group prefixes on the Top Folders sheet and the TopFolder column in Detail Data (controlled by -FolderDepth).'),
            @('Anonymized keys',         'When run with -AnonymizeKeys, object filenames are replaced with a short SHA-256 hash while preserving folder prefixes (up to -FolderDepth) and file extensions so reports can be shared safely.'),
            @('Times and dates',         "Local times use the time zone '$TimeZoneId' (the script's -TimeZoneId parameter). UTC columns are also in 'Detail Data'.")
        )
        if (-not $NoCostSheet) { $glossary += ,@('Cost estimates', "Only on the separate 'Cost Estimate' sheet: based on the price per TB per month in cell C4 of that sheet (yellow, editable) and 1 TB = 1,024 GB. Estimates only - check your Wasabi invoice and plan terms (for example minimum storage duration).") }

        Set-Merged $wg $gRow 2 $gRow 3 'The sheets in this workbook' @{ Bold = $true; Size = 12; Fg = $cWhite; Bg = $cBlue; V = 'Center' }
        $gRow++
        foreach ($g in $sheetGuide) {
            $wg.Cells[$gRow, 2].Value = $g[0]; $wg.Cells[$gRow, 3].Value = $g[1]
            Format-Range -Range $wg.Cells[$gRow, 2, $gRow, 3] -Wrap -V 'Top' -Border
            $wg.Cells[$gRow, 2].Style.Font.Bold = $true
            $wg.Row($gRow).Height = [math]::Max(18, 14 * [math]::Ceiling($g[1].Length / 105.0) + 4)
            $gRow++
        }
        $gRow++
        Set-Merged $wg $gRow 2 $gRow 3 'Glossary - terms in plain English' @{ Bold = $true; Size = 12; Fg = $cWhite; Bg = $cBlue; V = 'Center' }
        $gRow++
        foreach ($g in $glossary) {
            $wg.Cells[$gRow, 2].Value = $g[0]; $wg.Cells[$gRow, 3].Value = $g[1]
            Format-Range -Range $wg.Cells[$gRow, 2, $gRow, 3] -Wrap -V 'Top' -Border
            $wg.Cells[$gRow, 2].Style.Font.Bold = $true
            $wg.Row($gRow).Height = [math]::Max(18, 14 * [math]::Ceiling($g[1].Length / 105.0) + 4)
            $gRow++
        }

        # ================= Detail Data (one or more sheets) =================
        if ($detailParts.Count -gt 0) {
            $detailWidths = @(28, 56, 38, 28, 9, 12, 10, 14, 20, 20, 20, 14, 18, 20, 20, 14, 10, 36, 30)   # columns A..S
            for ($part = 1; $part -le $detailParts.Count; $part++) {
                $pinfo  = $detailParts[$part - 1]
                $shName = if ($detailSheets -gt 1) { "Detail Data $part" } else { 'Detail Data' }
                Write-Host ("   Writing sheet '{0}' ({1:N0} rows) - this can take several minutes ..." -f $shName, [int64]$pinfo.rows)
                $slice = Import-Csv -Path $pinfo.path -Encoding UTF8
                # no -AutoSize here: auto-sizing a million rows is extremely slow, widths are set by hand below
                $null = $slice | Export-Excel -ExcelPackage $pkg -WorksheetName $shName -TableName ("RetentionDetail{0}" -f $part) `
                            -TableStyle Medium2 -FreezeTopRow -NoNumberConversion VersionId, ETag, Key -PassThru
                $wd = $wb.Worksheets[$shName]
                $wd.TabColor = [System.Drawing.Color]::DimGray
                for ($c = 0; $c -lt $detailWidths.Count; $c++) { $wd.Column($c + 1).Width = $detailWidths[$c] }
                $slice = $null
                [GC]::Collect()
            }
        } else {
            Write-Host "   No detail sheet in the workbook (-ExcelDetail None) - the full list is in the CSV." -ForegroundColor Yellow
        }

        try { $wb.View.ActiveTab = 0 } catch { }
        try { $wb.Calculate() } catch { }
        $pkg.SaveAs([System.IO.FileInfo]::new($xlsxFile))
        $pkg.Dispose()
        $pkg = $null
        $xlsxOk = $true
    } catch {
        Write-Warning "Could not create the Excel report: $($_.Exception.Message)  (line $($_.InvocationInfo.ScriptLineNumber)). Writing CSV files instead."
        if ($pkg) { try { $pkg.Dispose() } catch { } }
        $needCsv = $true
    }
}

# ---- 4d. CSV output: the collector already wrote it when it was needed; if the workbook failed, ask it to export now ----
if ($needCsv -and -not (Test-Path $detailCsv)) {
    Write-Host "   Writing the detail CSV ..."
    $sumExport = Join-Path $workDir 'summary_export.json'
    $rc2 = Invoke-Collector -ExtraArgs @('--stage', 'export') -SummaryPath $sumExport
    if ($rc2 -ne 0) { Write-Warning "The CSV export failed (exit code $rc2)." }
}

# ---- Finish: only file locations are shown, not the report itself ----
if ($errors -gt 0) {
    Write-Warning "$errors versions could not be read - see the 'Error' column. Re-run with -Resume to retry only those."
}
Write-Host ""
if ($xlsxOk)  { Write-Host "Excel report : $xlsxFile   (Dashboard, Retention Cohorts, Expiry Timeline, Top Folders ... open THIS file for the statistics)" -ForegroundColor Green }
if ($needCsv) {
    Write-Host "Detail CSV   : $detailCsv" -ForegroundColor Green
    if (Test-Path $expiryCsv) { Write-Host "Expiry CSV   : $expiryCsv" -ForegroundColor Green }
}
if ($Rpt.db -and (Test-Path $Rpt.db)) { Write-Host ("Checkpoint   : {0}  ({1:N1} GB - safe to delete after a successful run)" -f $Rpt.db, ((Get-Item $Rpt.db).Length / 1GB)) }
try { Remove-Item -Path $workDir -Recurse -Force -ErrorAction SilentlyContinue } catch { }
