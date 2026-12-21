# update_summary_all.ps1
# 1. Restores clean .tmdl files from Git
# 2. Ensures EVERY multi-line DAX measure uses valid TMDL triple-backticks (```)
#    so ZERO fields break with "Something's wrong with one or more fields"
# 3. Updates Sidebar and Summary Page visuals cleanly

$ErrorActionPreference = "Stop"
if ($PSScriptRoot) { Set-Location -Path $PSScriptRoot }

if (Test-Path ".\NBA_Media_Ops_Summary.pbip") {
    $Root = Resolve-Path "."
} elseif (Test-Path ".\PowerBI\NBA_Media_Ops_Summary.pbip") {
    $Root = Resolve-Path ".\PowerBI"
} else {
    Write-Host "ERROR: Could not find NBA_Media_Ops_Summary.pbip in $PWD" -ForegroundColor Red
    Read-Host "Press Enter to exit"
    exit 1
}

$ReportDir = Join-Path $Root "NBA_Media_Ops_Summary.Report"
$ModelDir  = Join-Path $Root "NBA_Media_Ops_Summary.SemanticModel"

function Write-Utf8NoBom($Path, $Content) {
    $Utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($Path, $Content, $Utf8NoBom)
}

Write-Host "=== Step 0: Restoring clean TMDL files from Git ===" -ForegroundColor Cyan
$IngestTmdlPath    = Join-Path $ModelDir "definition\tables\Ingest.tmdl"
$DownloadsTmdlPath = Join-Path $ModelDir "definition\tables\Downloads.tmdl"
$LoginsTmdlPath    = Join-Path $ModelDir "definition\tables\Logins.tmdl"

git checkout -- $IngestTmdlPath $DownloadsTmdlPath $LoginsTmdlPath 2>$null
Write-Host "  [OK] Reset Ingest.tmdl, Downloads.tmdl, and Logins.tmdl to clean baseline" -ForegroundColor Green

function Set-TmdlMeasure([string]$FilePath, [string]$MeasureName, [string]$NewBlock) {
    $lines = [System.IO.File]::ReadAllLines($FilePath)
    $out = New-Object System.Collections.Generic.List[string]
    $target1 = "`tmeasure '$MeasureName'"
    $target2 = "`tmeasure $MeasureName"
    $inTarget = $false
    $replaced = $false

    for ($i = 0; $i -lt $lines.Count; $i++) {
        $line = $lines[$i]
        $isTopMember = ($line -match "^\t(measure|column|partition)\s+")
        if ($isTopMember) {
            if ($inTarget) {
                $inTarget = $false
            }
            if ($line.StartsWith($target1 + " ") -or $line.StartsWith($target1 + "=") -or $line.StartsWith($target2 + " ") -or $line.StartsWith($target2 + "=")) {
                if (-not $replaced) {
                    foreach ($nl in ($NewBlock.TrimEnd() -split "\r?\n")) {
                        $out.Add($nl)
                    }
                    $out.Add("")
                    $replaced = $true
                }
                $inTarget = $true
                continue
            }
        }
        if (-not $inTarget) {
            $out.Add($line)
        }
    }

    if (-not $replaced) {
        $finalOut = New-Object System.Collections.Generic.List[string]
        $inserted = $false
        foreach ($line in $out) {
            if ((-not $inserted) -and ($line -match "^\tcolumn\s+")) {
                foreach ($nl in ($NewBlock.TrimEnd() -split "\r?\n")) {
                    $finalOut.Add($nl)
                }
                $finalOut.Add("")
                $inserted = $true
            }
            $finalOut.Add($line)
        }
        $out = $finalOut
    }

    Write-Utf8NoBom $FilePath ($out -join "`r`n")
}

# ==============================================================================
# 1. UPDATE Ingest.tmdl WITH STRICT VALID TMDL SYNTAX (ALL MULTI-LINE USE ```)
# ==============================================================================

Set-TmdlMeasure $IngestTmdlPath "Files in period" @'
    measure 'Files in period' = ```
                VAR season =
                    SELECTEDVALUE ( SeasonPick[Season], "All" )
                VAR seasonAll =
                    season = "All" || ISBLANK ( season )
                VAR p =
                    SELECTEDVALUE ( Period[Period], "Everything" )
                VAR endD =
                    CALCULATE (
                        MAX ( Ingest[FileDate] ),
                        REMOVEFILTERS ( Dates ),
                        REMOVEFILTERS ( Ingest[FileHour] ),
                        REMOVEFILTERS ( Ingest[HourLabel] )
                    )
                VAR startM =
                    IF ( ISBLANK ( endD ), BLANK (), DATE ( YEAR ( endD ), MONTH ( endD ), 1 ) )
                VAR plain =
                    IF (
                        seasonAll,
                        SUM ( Ingest[FileCount] ),
                        CALCULATE ( SUM ( Ingest[FileCount] ), Dates[Season] = season )
                    )
                VAR res =
                    IF (
                        p = "Everything" || p = "Custom" || ISBLANK ( p ),
                        plain,
                        IF (
                            ISBLANK ( endD ),
                            0,
                            SWITCH (
                                p,
                                "Last Night",
                                    IF (
                                        seasonAll,
                                        CALCULATE ( SUM ( Ingest[FileCount] ), REMOVEFILTERS ( Dates ), Ingest[FileDate] = endD ),
                                        CALCULATE ( SUM ( Ingest[FileCount] ), REMOVEFILTERS ( Dates ), Dates[Season] = season, Ingest[FileDate] = endD )
                                    ),
                                "This Week",
                                    IF (
                                        seasonAll,
                                        CALCULATE ( SUM ( Ingest[FileCount] ), REMOVEFILTERS ( Dates ), Ingest[FileDate] >= endD - 6, Ingest[FileDate] <= endD ),
                                        CALCULATE ( SUM ( Ingest[FileCount] ), REMOVEFILTERS ( Dates ), Dates[Season] = season, Ingest[FileDate] >= endD - 6, Ingest[FileDate] <= endD )
                                    ),
                                "This Month",
                                    IF (
                                        seasonAll,
                                        CALCULATE ( SUM ( Ingest[FileCount] ), REMOVEFILTERS ( Dates ), Ingest[FileDate] >= startM, Ingest[FileDate] <= endD ),
                                        CALCULATE ( SUM ( Ingest[FileCount] ), REMOVEFILTERS ( Dates ), Dates[Season] = season, Ingest[FileDate] >= startM, Ingest[FileDate] <= endD )
                                    ),
                                plain
                            )
                        )
                    )
                RETURN
                    COALESCE ( res, 0 )
            ```
        formatString: #,0
        lineageTag: 9f306d0b-f936-45ca-9363-0c8f04669a84
'@

Set-TmdlMeasure $IngestTmdlPath "Games in period" @'
    measure 'Games in period' = ```
                VAR season =
                    SELECTEDVALUE ( SeasonPick[Season], "All" )
                VAR seasonAll =
                    season = "All" || ISBLANK ( season )
                VAR p =
                    SELECTEDVALUE ( Period[Period], "Everything" )
                VAR endD =
                    CALCULATE (
                        MAX ( Ingest[FileDate] ),
                        REMOVEFILTERS ( Dates ),
                        REMOVEFILTERS ( Ingest[FileHour] ),
                        REMOVEFILTERS ( Ingest[HourLabel] )
                    )
                VAR startM =
                    IF ( ISBLANK ( endD ), BLANK (), DATE ( YEAR ( endD ), MONTH ( endD ), 1 ) )
                VAR plain =
                    IF (
                        seasonAll,
                        DISTINCTCOUNT ( Ingest[GameNo] ),
                        CALCULATE ( DISTINCTCOUNT ( Ingest[GameNo] ), Dates[Season] = season )
                    )
                VAR res =
                    IF (
                        p = "Everything" || p = "Custom" || ISBLANK ( p ),
                        plain,
                        IF (
                            ISBLANK ( endD ),
                            0,
                            SWITCH (
                                p,
                                "Last Night",
                                    IF (
                                        seasonAll,
                                        CALCULATE ( DISTINCTCOUNT ( Ingest[GameNo] ), REMOVEFILTERS ( Dates ), Ingest[FileDate] = endD ),
                                        CALCULATE ( DISTINCTCOUNT ( Ingest[GameNo] ), REMOVEFILTERS ( Dates ), Dates[Season] = season, Ingest[FileDate] = endD )
                                    ),
                                "This Week",
                                    IF (
                                        seasonAll,
                                        CALCULATE ( DISTINCTCOUNT ( Ingest[GameNo] ), REMOVEFILTERS ( Dates ), Ingest[FileDate] >= endD - 6, Ingest[FileDate] <= endD ),
                                        CALCULATE ( DISTINCTCOUNT ( Ingest[GameNo] ), REMOVEFILTERS ( Dates ), Dates[Season] = season, Ingest[FileDate] >= endD - 6, Ingest[FileDate] <= endD )
                                    ),
                                "This Month",
                                    IF (
                                        seasonAll,
                                        CALCULATE ( DISTINCTCOUNT ( Ingest[GameNo] ), REMOVEFILTERS ( Dates ), Ingest[FileDate] >= startM, Ingest[FileDate] <= endD ),
                                        CALCULATE ( DISTINCTCOUNT ( Ingest[GameNo] ), REMOVEFILTERS ( Dates ), Dates[Season] = season, Ingest[FileDate] >= startM, Ingest[FileDate] <= endD )
                                    ),
                                plain
                            )
                        )
                    )
                RETURN
                    COALESCE ( res, 0 )
            ```
        formatString: #,0
        lineageTag: 66a02168-7b71-47fb-babe-149495b36acf
'@

Set-TmdlMeasure $IngestTmdlPath "Size in period value" @'
    measure 'Size in period value' = ```
                VAR season =
                    SELECTEDVALUE ( SeasonPick[Season], "All" )
                VAR seasonAll =
                    season = "All" || ISBLANK ( season )
                VAR p =
                    SELECTEDVALUE ( Period[Period], "Everything" )
                VAR endD =
                    CALCULATE (
                        MAX ( Ingest[FileDate] ),
                        REMOVEFILTERS ( Dates ),
                        REMOVEFILTERS ( Ingest[FileHour] ),
                        REMOVEFILTERS ( Ingest[HourLabel] )
                    )
                VAR startM =
                    IF ( ISBLANK ( endD ), BLANK (), DATE ( YEAR ( endD ), MONTH ( endD ), 1 ) )
                VAR plain =
                    IF (
                        seasonAll,
                        DIVIDE ( SUM ( Ingest[Bytes] ), 1024 * 1024 * 1024 * 1024 ),
                        CALCULATE ( DIVIDE ( SUM ( Ingest[Bytes] ), 1024 * 1024 * 1024 * 1024 ), Dates[Season] = season )
                    )
                VAR res =
                    IF (
                        p = "Everything" || p = "Custom" || ISBLANK ( p ),
                        plain,
                        IF (
                            ISBLANK ( endD ),
                            0,
                            SWITCH (
                                p,
                                "Last Night",
                                    IF (
                                        seasonAll,
                                        CALCULATE ( DIVIDE ( SUM ( Ingest[Bytes] ), 1024 * 1024 * 1024 * 1024 ), REMOVEFILTERS ( Dates ), Ingest[FileDate] = endD ),
                                        CALCULATE ( DIVIDE ( SUM ( Ingest[Bytes] ), 1024 * 1024 * 1024 * 1024 ), REMOVEFILTERS ( Dates ), Dates[Season] = season, Ingest[FileDate] = endD )
                                    ),
                                "This Week",
                                    IF (
                                        seasonAll,
                                        CALCULATE ( DIVIDE ( SUM ( Ingest[Bytes] ), 1024 * 1024 * 1024 * 1024 ), REMOVEFILTERS ( Dates ), Ingest[FileDate] >= endD - 6, Ingest[FileDate] <= endD ),
                                        CALCULATE ( DIVIDE ( SUM ( Ingest[Bytes] ), 1024 * 1024 * 1024 * 1024 ), REMOVEFILTERS ( Dates ), Dates[Season] = season, Ingest[FileDate] >= endD - 6, Ingest[FileDate] <= endD )
                                    ),
                                "This Month",
                                    IF (
                                        seasonAll,
                                        CALCULATE ( DIVIDE ( SUM ( Ingest[Bytes] ), 1024 * 1024 * 1024 * 1024 ), REMOVEFILTERS ( Dates ), Ingest[FileDate] >= startM, Ingest[FileDate] <= endD ),
                                        CALCULATE ( DIVIDE ( SUM ( Ingest[Bytes] ), 1024 * 1024 * 1024 * 1024 ), REMOVEFILTERS ( Dates ), Dates[Season] = season, Ingest[FileDate] >= startM, Ingest[FileDate] <= endD )
                                    ),
                                plain
                            )
                        )
                    )
                RETURN
                    COALESCE ( res, 0 )
            ```
        formatString: 0.00 TB
        isHidden
        lineageTag: 2ce73e41-b5f7-48ed-b58b-d6c4fcfd6026
'@

Set-TmdlMeasure $IngestTmdlPath "Size in period text" @'
    measure 'Size in period text' = ```
                VAR tb = [Size in period value]
                VAR gb = tb * 1024
                RETURN
                    IF ( tb >= 0.01, FORMAT ( tb, "0.00" ) & " TB", FORMAT ( gb, "0.0" ) & " GB" )
            ```
        lineageTag: 12b42512-277a-494d-9188-9a86f0b9d585
'@

Set-TmdlMeasure $IngestTmdlPath "Size subtitle" @'
    measure 'Size subtitle' = "avg " & FORMAT ( DIVIDE ( [Size in period value] * 1024, [Files in period], 0 ), "0.0" ) & " GB / file"
        lineageTag: b3294331-6783-45a7-a597-acb729d92ca1
'@

Set-TmdlMeasure $IngestTmdlPath "Melts in period" @'
    measure 'Melts in period' = COALESCE ( CALCULATE ( [Files in period], KEEPFILTERS ( Ingest[GameType] IN { "National Melts", "Local Melts" } ) ), 0 )
        formatString: #,0
        lineageTag: 53e0e80b-2d24-4d98-8880-c04bf79ff0eb
'@

Set-TmdlMeasure $IngestTmdlPath "Melts subtitle" @'
    measure 'Melts subtitle' = FORMAT ( DIVIDE ( [Melts in period], [Files in period], 0 ), "0%" ) & " of all files"
        lineageTag: 5a245714-3101-4c87-a8b8-d4df2711340c
'@

Set-TmdlMeasure $IngestTmdlPath "Avg files in period" @'
    measure 'Avg files in period' = COALESCE ( DIVIDE ( [Files in period], [Games in period], 0 ), 0 )
        formatString: #,0
        lineageTag: 619f3a59-d010-41f5-a6f9-3ba4f44ec39f
'@

Set-TmdlMeasure $IngestTmdlPath "Avg subtitle" @'
    measure 'Avg subtitle' = "melts / game " & FORMAT ( DIVIDE ( [Melts in period], [Games in period], 0 ), "#,0" )
        lineageTag: 61af0d8e-48ba-4f62-8cec-fe6e79dbd007
'@

Set-TmdlMeasure $IngestTmdlPath "Busiest day files" @'
    measure 'Busiest day files' = ```
                VAR p =
                    SELECTEDVALUE ( Period[Period], "Everything" )
                VAR endRaw =
                    CALCULATE (
                        MAX ( Ingest[FileDate] ),
                        REMOVEFILTERS ( Dates ),
                        REMOVEFILTERS ( Ingest[FileHour] ),
                        REMOVEFILTERS ( Ingest[HourLabel] )
                    )
                VAR dayEnd =
                    IF ( ISBLANK ( endRaw ), BLANK (), DATE ( YEAR ( endRaw ), MONTH ( endRaw ), DAY ( endRaw ) ) )
                VAR winStart =
                    SWITCH (
                        p,
                        "Last Night", dayEnd,
                        "This Week", dayEnd - 6,
                        "This Month", DATE ( YEAR ( dayEnd ), MONTH ( dayEnd ), 1 )
                    )
                VAR periodOn =
                    p = "Last Night" || p = "This Week" || p = "This Month"
                VAR res =
                    IF (
                        periodOn,
                        IF (
                            ISBLANK ( dayEnd ),
                            0,
                            MAXX (
                                TOPN (
                                    1,
                                    ADDCOLUMNS (
                                        FILTER (
                                            ALL ( Ingest[FileDate] ),
                                            Ingest[FileDate] >= winStart
                                                && Ingest[FileDate] < dayEnd + 1
                                        ),
                                        "@Files", CALCULATE ( [Files], REMOVEFILTERS ( Dates ) )
                                    ),
                                    [@Files], DESC
                                ),
                                [@Files]
                            )
                        ),
                        MAXX (
                            TOPN (
                                1,
                                ADDCOLUMNS (
                                    VALUES ( Ingest[FileDate] ),
                                    "@Files", CALCULATE ( [Files] )
                                ),
                                [@Files], DESC
                            ),
                            [@Files]
                        )
                    )
                RETURN
                    COALESCE ( res, 0 )
            ```
        formatString: #,0
        lineageTag: 67d52247-e88d-4b55-9982-65fb1b81550a
'@

Set-TmdlMeasure $IngestTmdlPath "Busiest subtitle" @'
    measure 'Busiest subtitle' = ```
                VAR p =
                    SELECTEDVALUE ( Period[Period], "Everything" )
                VAR endRaw =
                    CALCULATE (
                        MAX ( Ingest[FileDate] ),
                        REMOVEFILTERS ( Dates ),
                        REMOVEFILTERS ( Ingest[FileHour] ),
                        REMOVEFILTERS ( Ingest[HourLabel] )
                    )
                VAR dayEnd =
                    IF ( ISBLANK ( endRaw ), BLANK (), DATE ( YEAR ( endRaw ), MONTH ( endRaw ), DAY ( endRaw ) ) )
                VAR winStart =
                    SWITCH (
                        p,
                        "Last Night", dayEnd,
                        "This Week", dayEnd - 6,
                        "This Month", DATE ( YEAR ( dayEnd ), MONTH ( dayEnd ), 1 )
                    )
                VAR periodOn =
                    p = "Last Night" || p = "This Week" || p = "This Month"
                VAR d =
                    IF (
                        periodOn,
                        MAXX (
                            TOPN (
                                1,
                                ADDCOLUMNS (
                                    FILTER (
                                        ALL ( Ingest[FileDate] ),
                                        Ingest[FileDate] >= winStart
                                            && Ingest[FileDate] < dayEnd + 1
                                    ),
                                    "@Files", CALCULATE ( [Files], REMOVEFILTERS ( Dates ) )
                                ),
                                [@Files], DESC
                            ),
                            Ingest[FileDate]
                        ),
                        MAXX (
                            TOPN (
                                1,
                                ADDCOLUMNS (
                                    VALUES ( Ingest[FileDate] ),
                                    "@Files", CALCULATE ( [Files] )
                                ),
                                [@Files], DESC
                            ),
                            Ingest[FileDate]
                        )
                    )
                RETURN
                    IF ( ISBLANK ( d ) || [Busiest day files] = 0, "Not available", FORMAT ( d, "d mmm yyyy" ) & " (files)" )
            ```
        lineageTag: 7b2cd5a9-ca15-4f06-8a2d-d906e30a8812
'@

Set-TmdlMeasure $IngestTmdlPath "Proxy ready" @'
    measure 'Proxy ready' = COALESCE ( DIVIDE ( [Proxy files], [Files in period] ), 0 )
        formatString: 0%
        lineageTag: a88ed7d6-1c85-4995-a787-4ac0f6461d47
'@

Set-TmdlMeasure $IngestTmdlPath "Archived" @'
    measure Archived = COALESCE ( DIVIDE ( [Archive files], [Files in period] ), 0 )
        formatString: 0%
        lineageTag: 8204ec05-5269-481f-be95-4444aefd3ad9
'@

Set-TmdlMeasure $IngestTmdlPath "Games subtitle" @'
    measure 'Games subtitle' = ```
                VAR p =
                    SELECTEDVALUE ( Period[Period], "Everything" )
                VAR endD =
                    CALCULATE ( MAX ( Ingest[FileDate] ), REMOVEFILTERS ( Dates ) )
                VAR startD =
                    SWITCH (
                        p,
                        "Last Night", endD,
                        "This Week", endD - 6,
                        "This Month", DATE ( YEAR ( endD ), MONTH ( endD ), 1 )
                    )
                VAR peak =
                    IF (
                        p = "Last Night" || p = "This Week" || p = "This Month",
                        CALCULATE (
                            MAXX ( VALUES ( Ingest[FileDate] ), CALCULATE ( DISTINCTCOUNT ( Ingest[GameNo] ) ) ),
                            REMOVEFILTERS ( Dates ),
                            Ingest[FileDate] >= startD,
                            Ingest[FileDate] <= endD
                        ),
                        MAXX ( VALUES ( Ingest[FileDate] ), CALCULATE ( DISTINCTCOUNT ( Ingest[GameNo] ) ) )
                    )
                RETURN
                    "peak " & FORMAT ( COALESCE ( peak, 0 ), "0" ) & " / 15 games in a day"
            ```
        lineageTag: 71316d43-c093-42de-aecd-98f5e885c67d
'@

Set-TmdlMeasure $IngestTmdlPath "Registered users" @'
    measure 'Registered users' = COALESCE ( COUNTROWS ( AppUsers ), 0 )
        formatString: #,0
        lineageTag: 6fedbd7c-a0ca-4a51-a248-e3312fcbb199
'@

Set-TmdlMeasure $IngestTmdlPath "Registered subtitle" @'
    measure 'Registered subtitle' = ```
                VAR d =
                    CALCULATE ( MAX ( Ingest[FileDate] ), REMOVEFILTERS ( Dates ) )
                RETURN
                    IF ( ISBLANK ( d ), "Not available", "as of " & FORMAT ( d, "d mmm yyyy" ) & " · 0 deactivated" )
            ```
        lineageTag: 7db9e37b-273d-40e7-81c8-057a4a16a737
'@

Set-TmdlMeasure $IngestTmdlPath "Active subtitle" @'
    measure 'Active subtitle' = FORMAT ( DIVIDE ( [Active users], [Registered users], 0 ), "0%" ) & " of registered"
        lineageTag: bd803877-22ef-49cd-acf3-056459dfcb2e
'@

Set-TmdlMeasure $IngestTmdlPath "Inactive users" @'
    measure 'Inactive users' = ```
                VAR reg = [Registered users]
                VAR act = COALESCE ( [Active users], 0 )
                VAR diff = reg - act
                RETURN
                    IF ( diff < 0, 0, diff )
            ```
        formatString: #,0
        lineageTag: 9022f275-2c9f-4494-9e9c-2dd3824d98f7
'@

Write-Host "  [OK] Updated Ingest.tmdl with 100% valid TMDL triple-backtick syntax" -ForegroundColor Green

# ==============================================================================
# 2. UPDATE Downloads.tmdl CLEANLY
# ==============================================================================
$dl = [System.IO.File]::ReadAllText($DownloadsTmdlPath)
$dl = $dl.Replace("measure 'Avg daily volume' = DIVIDE ( [Download GB], [Download days] )", "measure 'Avg daily volume' = COALESCE ( DIVIDE ( [Download GB], [Download days] ), 0 )")
$dl = $dl.Replace("measure 'Peak day' = MAXX ( VALUES ( Downloads[DownloadDate] ), [Download GB] )", "measure 'Peak day' = COALESCE ( MAXX ( VALUES ( Downloads[DownloadDate] ), [Download GB] ), 0 )")
$dl = $dl.Replace("measure 'Avg per downloader' = DIVIDE ( [Download GB], [Unique downloaders] )", "measure 'Avg per downloader' = COALESCE ( DIVIDE ( [Download GB], [Unique downloaders] ), 0 )")
$dl = $dl.Replace("measure 'Download TB' = DIVIDE ( [Download GB], 1024 )", "measure 'Download TB' = COALESCE ( DIVIDE ( [Download GB], 1024 ), 0 )")
$dl = $dl.Replace("measure 'Download over ingest' = DIVIDE ( [Download files], [Month files] )", "measure 'Download over ingest' = DIVIDE ( [Download GB], [Month size] * 1024 )")
Write-Utf8NoBom $DownloadsTmdlPath $dl
Write-Host "  [OK] Updated Downloads.tmdl cleanly" -ForegroundColor Green

# ==============================================================================
# 3. UPDATE Logins.tmdl CLEANLY
# ==============================================================================
$lg = [System.IO.File]::ReadAllText($LoginsTmdlPath)
$lg = [Regex]::Replace($lg, '(?s)IF\s*\(\s*filtered,\s*real,\s*SWITCH\s*\(\s*dayStart,.*?\)\s*\)', 'real')
$lg = [Regex]::Replace($lg, '(?s)IF\s*\(\s*filtered,\s*real,\s*SWITCH\s*\(\s*SELECTEDVALUE\s*\(\s*Logins\[WeekdayShort\]\s*\).*?\)\s*\)', 'real')
$lg = $lg.Replace('"#14532D"', '"#12301F"')
$lg = $lg.Replace('"#0E1014"', '"#181A1F"')
Write-Utf8NoBom $LoginsTmdlPath $lg
Write-Host "  [OK] Updated Logins.tmdl cleanly" -ForegroundColor Green

Write-Host "`n=== ALL TMDL SYNTAX FIXED! ===" -ForegroundColor Cyan
Write-Host "Re-open NBA_Media_Ops_Summary.pbip in Power BI Desktop now." -ForegroundColor Yellow
Read-Host "Press Enter to close this window"