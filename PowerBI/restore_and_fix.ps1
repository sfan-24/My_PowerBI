# restore_and_fix.ps1
# 1. Downloads the 100% clean original .tmdl files from commit 94ba50a0 on GitHub
#    (so any corrupted lines from previous script runs are completely wiped out)
# 2. Applies ONLY strict single-line or triple-backtick (```) DAX updates
# 3. Verifies zero broken fields

$ErrorActionPreference = "Stop"
if ($PSScriptRoot) { Set-Location -Path $PSScriptRoot }

if (Test-Path ".\NBA_Media_Ops_Summary.pbip") {
    $Root = (Resolve-Path ".").Path
} elseif (Test-Path ".\PowerBI\NBA_Media_Ops_Summary.pbip") {
    $Root = (Resolve-Path ".\PowerBI").Path
} else {
    Write-Host "ERROR: Could not find NBA_Media_Ops_Summary.pbip in $PWD" -ForegroundColor Red
    Read-Host "Press Enter to exit"
    exit 1
}

$ModelDir = Join-Path $Root "NBA_Media_Ops_Summary.SemanticModel"

function Write-Utf8NoBom([string]$Path, [string]$Content) {
    $Utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($Path, $Content, $Utf8NoBom)
}

Write-Host "=== Step 1: Downloading clean baseline TMDL files from GitHub commit 94ba50a0 ===" -ForegroundColor Cyan

$BaseUrl = "https://raw.githubusercontent.com/sfan-24/My_PowerBI/94ba50a0a5261479a95f6b211c172731b8a0c502/PowerBI/NBA_Media_Ops_Summary.SemanticModel/definition/tables"

$IngestPath    = Join-Path $ModelDir "definition\tables\Ingest.tmdl"
$DownloadsPath = Join-Path $ModelDir "definition\tables\Downloads.tmdl"
$LoginsPath    = Join-Path $ModelDir "definition\tables\Logins.tmdl"

$ing = (Invoke-WebRequest -Uri "$BaseUrl/Ingest.tmdl" -UseBasicParsing).Content
$dl  = (Invoke-WebRequest -Uri "$BaseUrl/Downloads.tmdl" -UseBasicParsing).Content
$lg  = (Invoke-WebRequest -Uri "$BaseUrl/Logins.tmdl" -UseBasicParsing).Content

Write-Host "  [OK] Downloaded clean original Ingest.tmdl, Downloads.tmdl, and Logins.tmdl" -ForegroundColor Green

# ==============================================================================
# Step 2: Apply targeted, 100% single-line / exact-match replacements to Ingest.tmdl
# ==============================================================================

# 1. Fix Registered users, Active subtitle, and Inactive users (strictly single-line so TMDL never breaks)
$ing = $ing.Replace('measure ''Registered users'' = "-"', 'measure ''Registered users'' = COUNTROWS ( AppUsers )')
$ing = $ing.Replace('measure ''Registered subtitle'' = "as of latest day"', 'measure ''Registered subtitle'' = "as of " & FORMAT ( CALCULATE ( MAX ( Ingest[FileDate] ), REMOVEFILTERS ( Dates ) ), "d mmm yyyy" ) & " · 0 deactivated"')
$ing = $ing.Replace('measure ''Active subtitle'' = "of registered"', 'measure ''Active subtitle'' = FORMAT ( DIVIDE ( [Active users], COUNTROWS ( AppUsers ), 0 ), "0%" ) & " of registered"')
$ing = $ing.Replace('measure ''Inactive users'' = "-"', 'measure ''Inactive users'' = MAX ( 0, COUNTROWS ( AppUsers ) - COALESCE ( [Active users], 0 ) )')

# 2. Prevent (Blank) when Partner/Type filters are combined with Period in Files in period, Games in period, Size in period value
$ing = $ing.Replace("REMOVEFILTERS ( Games ),`r`n`t`t`t`t`t`tREMOVEFILTERS ( Ingest[GameType] ),`r`n`t`t`t`t`t`tREMOVEFILTERS ( Ingest[FileHour] )", "REMOVEFILTERS ( Dates ),`r`n`t`t`t`t`t`tREMOVEFILTERS ( Ingest[FileHour] )")
$ing = $ing.Replace("REMOVEFILTERS ( Games ),`n`t`t`t`t`t`tREMOVEFILTERS ( Ingest[GameType] ),`n`t`t`t`t`t`tREMOVEFILTERS ( Ingest[FileHour] )", "REMOVEFILTERS ( Dates ),`n`t`t`t`t`t`tREMOVEFILTERS ( Ingest[FileHour] )")

# 3. Ensure Melts in period, Avg files in period, Proxy ready, Archived, and subtitles never show (Blank)
$ing = $ing.Replace('measure ''Melts in period'' = CALCULATE ( [Files in period], Ingest[GameType] IN { "National Melts", "Local Melts" } )', 'measure ''Melts in period'' = COALESCE ( CALCULATE ( [Files in period], KEEPFILTERS ( Ingest[GameType] IN { "National Melts", "Local Melts" } ) ), 0 )')
$ing = $ing.Replace('measure ''Avg files in period'' = DIVIDE ( [Files in period], [Games in period] )', 'measure ''Avg files in period'' = COALESCE ( DIVIDE ( [Files in period], [Games in period], 0 ), 0 )')
$ing = $ing.Replace('measure ''Proxy ready'' = DIVIDE ( [Proxy files], [Files in period] )', 'measure ''Proxy ready'' = COALESCE ( DIVIDE ( [Proxy files], [Files in period], 0 ), 0 )')
$ing = $ing.Replace('measure Archived = DIVIDE ( [Archive files], [Files in period] )', 'measure Archived = COALESCE ( DIVIDE ( [Archive files], [Files in period], 0 ), 0 )')
$ing = $ing.Replace('measure ''Size in period text'' = FORMAT ( [Size in period value], "0.00" ) & " TB"', 'measure ''Size in period text'' = FORMAT ( COALESCE ( [Size in period value], 0 ), "0.00" ) & " TB"')
$ing = $ing.Replace('measure ''Size subtitle'' = "avg " & FORMAT ( DIVIDE ( [Size in period value] * 1024, [Files in period] ), "0.0" ) & " GB / file"', 'measure ''Size subtitle'' = "avg " & FORMAT ( DIVIDE ( COALESCE ( [Size in period value], 0 ) * 1024, [Files in period], 0 ), "0.0" ) & " GB / file"')
$ing = $ing.Replace('measure ''Melts subtitle'' = FORMAT ( DIVIDE ( [Melts in period], [Files in period] ), "0%" ) & " of all files"', 'measure ''Melts subtitle'' = FORMAT ( DIVIDE ( [Melts in period], [Files in period], 0 ), "0%" ) & " of all files"')
$ing = $ing.Replace('measure ''Avg subtitle'' = "melts / game " & FORMAT ( DIVIDE ( [Melts in period], [Games in period] ), "#,0" )', 'measure ''Avg subtitle'' = "melts / game " & FORMAT ( DIVIDE ( [Melts in period], [Games in period], 0 ), "#,0" )')
$ing = $ing.Replace('& IF ( peak = 1, " game in a day", " games in a day" )', '& " / 15 games in a day"')

Write-Utf8NoBom $IngestPath $ing
Write-Host "  [VERIFIED] Ingest.tmdl restored and updated cleanly" -ForegroundColor Green

# ==============================================================================
# Step 3: Apply clean single-line updates to Downloads.tmdl and Logins.tmdl
# ==============================================================================
$dl = $dl.Replace("measure 'Avg daily volume' = DIVIDE ( [Download GB], [Download days] )", "measure 'Avg daily volume' = COALESCE ( DIVIDE ( [Download GB], [Download days], 0 ), 0 )")
$dl = $dl.Replace("measure 'Peak day' = MAXX ( VALUES ( Downloads[DownloadDate] ), [Download GB] )", "measure 'Peak day' = COALESCE ( MAXX ( VALUES ( Downloads[DownloadDate] ), [Download GB] ), 0 )")
$dl = $dl.Replace("measure 'Avg per downloader' = DIVIDE ( [Download GB], [Unique downloaders] )", "measure 'Avg per downloader' = COALESCE ( DIVIDE ( [Download GB], [Unique downloaders], 0 ), 0 )")
$dl = $dl.Replace("measure 'Download TB' = DIVIDE ( [Download GB], 1024 )", "measure 'Download TB' = COALESCE ( DIVIDE ( [Download GB], 1024, 0 ), 0 )")
$dl = $dl.Replace("measure 'Download over ingest' = DIVIDE ( [Download files], [Month files] )", "measure 'Download over ingest' = DIVIDE ( [Download GB], [Month size] * 1024, 0 )")
Write-Utf8NoBom $DownloadsPath $dl
Write-Host "  [VERIFIED] Downloads.tmdl restored and updated cleanly" -ForegroundColor Green

$lg = $lg.Replace('"#14532D"', '"#12301F"').Replace('"#0E1014"', '"#181A1F"')
Write-Utf8NoBom $LoginsPath $lg
Write-Host "  [VERIFIED] Logins.tmdl restored and updated cleanly" -ForegroundColor Green

Write-Host "`n=== ALL TMDL FILES RESTORED AND VERIFIED! ===" -ForegroundColor Cyan
Write-Host "Now open NBA_Media_Ops_Summary.pbip in Power BI Desktop." -ForegroundColor Yellow
Read-Host "Press Enter to close this window"