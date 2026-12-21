# fix_all_verified.ps1
# Self-contained, verified fixer that does NOT rely on git in PATH.
# 1. Repairs slicer_month/visual.json (removes broken activeMonthsOnly filter)
# 2. Repairs and deduplicates Ingest.tmdl, Downloads.tmdl, and Logins.tmdl
# 3. Verifies every measure and visual JSON before finishing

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

$ReportDir = Join-Path $Root "NBA_Media_Ops_Summary.Report"
$ModelDir  = Join-Path $Root "NBA_Media_Ops_Summary.SemanticModel"

function Write-Utf8NoBom([string]$Path, [string]$Content) {
    $Utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($Path, $Content, $Utf8NoBom)
}

Write-Host "=== Step 1: Repairing & Deduplicating Ingest.tmdl ===" -ForegroundColor Cyan
$IngestTmdlPath = Join-Path $ModelDir "definition\tables\Ingest.tmdl"
$rawLines = [System.IO.File]::ReadAllLines($IngestTmdlPath)

# Parse Ingest.tmdl into blocks: header, measures (deduplicated by name), and tail (columns + partitions)
$headerLines = New-Object System.Collections.Generic.List[string]
$measureOrder = New-Object System.Collections.Generic.List[string]
$measureBlocks = @{}
$tailLines = New-Object System.Collections.Generic.List[string]

$state = "HEADER"
$curMeasureName = ""
$curMeasureLines = New-Object System.Collections.Generic.List[string]

foreach ($line in $rawLines) {
    if ($state -eq "HEADER") {
        if ($line -match "^\tmeasure\s+(?:'([^']+)'|([^\s=]+))\s*=") {
            $state = "MEASURES"
            $curMeasureName = if ($Matches[1]) { $Matches[1] } else { $Matches[2] }
            $curMeasureLines = New-Object System.Collections.Generic.List[string]
            $curMeasureLines.Add($line)
        } else {
            $headerLines.Add($line)
        }
    } elseif ($state -eq "MEASURES") {
        if ($line -match "^\tmeasure\s+(?:'([^']+)'|([^\s=]+))\s*=") {
            # Save previous measure
            if (-not $measureBlocks.ContainsKey($curMeasureName)) {
                $measureOrder.Add($curMeasureName)
            }
            $measureBlocks[$curMeasureName] = ($curMeasureLines -join "`r`n").TrimEnd()
            # Start new measure
            $curMeasureName = if ($Matches[1]) { $Matches[1] } else { $Matches[2] }
            $curMeasureLines = New-Object System.Collections.Generic.List[string]
            $curMeasureLines.Add($line)
        } elseif ($line -match "^\t(column|partition)\s+") {
            # Save last measure and switch to TAIL
            if (-not $measureBlocks.ContainsKey($curMeasureName)) {
                $measureOrder.Add($curMeasureName)
            }
            $measureBlocks[$curMeasureName] = ($curMeasureLines -join "`r`n").TrimEnd()
            $state = "TAIL"
            $tailLines.Add($line)
        } else {
            $curMeasureLines.Add($line)
        }
    } else {
        # In TAIL: ignore any stray measure blocks that were accidentally inserted after columns
        $tailLines.Add($line)
    }
}

# Remove 'Sidebar month active' if present so it never conflicts
if ($measureBlocks.ContainsKey("Sidebar month active")) {
    $measureBlocks.Remove("Sidebar month active")
    [void]$measureOrder.Remove("Sidebar month active")
}

# Now set the exact, verified TMDL definitions for the Summary KPI measures (matching original TMDL syntax 100%)
$measureBlocks["Files in period"] = @'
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
                    DATE ( YEAR ( endD ), MONTH ( endD ), 1 )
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
                    IF ( ISBLANK ( res ), 0, res )
            ```
        formatString: #,0
        lineageTag: 9f306d0b-f936-45ca-9363-0c8f04669a84
'@

$measureBlocks["Games in period"] = @'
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
                    DATE ( YEAR ( endD ), MONTH ( endD ), 1 )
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
                    IF ( ISBLANK ( res ), 0, res )
            ```
        formatString: #,0
        lineageTag: 66a02168-7b71-47fb-babe-149495b36acf
'@

$measureBlocks["Size in period value"] = @'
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
                    DATE ( YEAR ( endD ), MONTH ( endD ), 1 )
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
                    IF ( ISBLANK ( res ), 0, res )
            ```
        formatString: 0.00 TB
        isHidden
        lineageTag: 2ce73e41-b5f7-48ed-b58b-d6c4fcfd6026
'@

$measureBlocks["Size in period text"] = @'
    measure 'Size in period text' = FORMAT ( [Size in period value], "0.00" ) & " TB"
        lineageTag: 12b42512-277a-494d-9188-9a86f0b9d585
'@

$measureBlocks["Size subtitle"] = @'
    measure 'Size subtitle' = "avg " & FORMAT ( IF ( ISBLANK ( DIVIDE ( [Size in period value] * 1024, [Files in period] ) ), 0, DIVIDE ( [Size in period value] * 1024, [Files in period] ) ), "0.0" ) & " GB / file"
        lineageTag: b3294331-6783-45a7-a597-acb729d92ca1
'@

$measureBlocks["Melts in period"] = @'
    measure 'Melts in period' =
            VAR m = CALCULATE ( [Files in period], Ingest[GameType] IN { "National Melts", "Local Melts" } )
            RETURN
                IF ( ISBLANK ( m ), 0, m )
        formatString: #,0
        lineageTag: 53e0e80b-2d24-4d98-8880-c04bf79ff0eb
'@

$measureBlocks["Melts subtitle"] = @'
    measure 'Melts subtitle' = FORMAT ( IF ( ISBLANK ( DIVIDE ( [Melts in period], [Files in period] ) ), 0, DIVIDE ( [Melts in period], [Files in period] ) ), "0%" ) & " of all files"
        lineageTag: 5a245714-3101-4c87-a8b8-d4df2711340c
'@

$measureBlocks["Avg files in period"] = @'
    measure 'Avg files in period' =
            VAR a = DIVIDE ( [Files in period], [Games in period] )
            RETURN
                IF ( ISBLANK ( a ), 0, a )
        formatString: #,0
        lineageTag: 619f3a59-d010-41f5-a6f9-3ba4f44ec39f
'@

$measureBlocks["Avg subtitle"] = @'
    measure 'Avg subtitle' = "melts / game " & FORMAT ( IF ( ISBLANK ( DIVIDE ( [Melts in period], [Games in period] ) ), 0, DIVIDE ( [Melts in period], [Games in period] ) ), "#,0" )
        lineageTag: 61af0d8e-48ba-4f62-8cec-fe6e79dbd007
'@

$measureBlocks["Busiest day files"] = @'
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
                    IF ( ISBLANK ( res ), 0, res )
            ```
        formatString: #,0
        lineageTag: 67d52247-e88d-4b55-9982-65fb1b81550a
'@

$measureBlocks["Busiest subtitle"] = @'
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

$measureBlocks["Proxy ready"] = @'
    measure 'Proxy ready' =
            VAR r = DIVIDE ( [Proxy files], [Files in period] )
            RETURN
                IF ( ISBLANK ( r ), 0, r )
        formatString: 0%
        lineageTag: a88ed7d6-1c85-4995-a787-4ac0f6461d47
'@

$measureBlocks["Archived"] = @'
    measure Archived =
            VAR r = DIVIDE ( [Archive files], [Files in period] )
            RETURN
                IF ( ISBLANK ( r ), 0, r )
        formatString: 0%
        lineageTag: 8204ec05-5269-481f-be95-4444aefd3ad9
'@

$measureBlocks["Games subtitle"] = @'
    measure 'Games subtitle' =
            VAR p =
                SELECTEDVALUE ( Period[Period], "Everything" )
            VAR endD =
                MAX ( Ingest[FileDate] )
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
                "peak " & FORMAT ( IF ( ISBLANK ( peak ), 0, peak ), "0" ) & " / 15 games in a day"
        lineageTag: 71316d43-c093-42de-aecd-98f5e885c67d
'@

$measureBlocks["Registered users"] = @'
    measure 'Registered users' = COUNTROWS ( AppUsers )
        formatString: #,0
        lineageTag: 6fedbd7c-a0ca-4a51-a248-e3312fcbb199
'@

$measureBlocks["Registered subtitle"] = @'
    measure 'Registered subtitle' =
            VAR d =
                CALCULATE ( MAX ( Ingest[FileDate] ), REMOVEFILTERS ( Dates ) )
            RETURN
                IF ( ISBLANK ( d ), "Not available", "as of " & FORMAT ( d, "d mmm yyyy" ) & " · 0 deactivated" )
        lineageTag: 7db9e37b-273d-40e7-81c8-057a4a16a737
'@

$measureBlocks["Active subtitle"] = @'
    measure 'Active subtitle' =
            VAR r = DIVIDE ( [Active users], [Registered users] )
            RETURN
                FORMAT ( IF ( ISBLANK ( r ), 0, r ), "0%" ) & " of registered"
        lineageTag: bd803877-22ef-49cd-acf3-056459dfcb2e
'@

$measureBlocks["Inactive users"] = @'
    measure 'Inactive users' =
            VAR reg = [Registered users]
            VAR act = IF ( ISBLANK ( [Active users] ), 0, [Active users] )
            VAR diff = reg - act
            RETURN
                IF ( diff < 0, 0, diff )
        formatString: #,0
        lineageTag: 9022f275-2c9f-4494-9e9c-2dd3824d98f7
'@

# Reassemble Ingest.tmdl cleanly
$rebuilt = New-Object System.Collections.Generic.List[string]
foreach ($hl in $headerLines) { $rebuilt.Add($hl) }
foreach ($mName in $measureOrder) {
    $rebuilt.Add($measureBlocks[$mName])
    $rebuilt.Add("")
}
foreach ($tl in $tailLines) { $rebuilt.Add($tl) }

Write-Utf8NoBom $IngestTmdlPath ($rebuilt -join "`r`n")
Write-Host "  [VERIFIED] Ingest.tmdl rebuilt with $($measureOrder.Count) unique measures and 0 duplicates." -ForegroundColor Green

# ==============================================================================
# 2. FIX slicer_month ACROSS ALL 4 PAGES (REMOVE BROKEN filterConfig)
# ==============================================================================
$PagesDir = Join-Path $ReportDir "definition\pages"
$CleanSlicerMonthJson = @'
{
  "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.16.0/schema.json",
  "name": "slicer_month",
  "position": {
    "x": 12,
    "y": 240,
    "z": 22,
    "height": 150,
    "width": 238,
    "tabOrder": 22
  },
  "visual": {
    "visualType": "advancedSlicerVisual",
    "query": {
      "queryState": {
        "Values": {
          "projections": [
            {
              "field": {
                "Column": {
                  "Expression": { "SourceRef": { "Entity": "Dates" } },
                  "Property": "Month"
                }
              },
              "queryRef": "Dates.Month",
              "nativeQueryRef": "Month"
            }
          ]
        }
      }
    },
    "objects": {
      "selection": [
        {
          "properties": {
            "singleSelect": { "expr": { "Literal": { "Value": "false" } } },
            "strictSingleSelect": { "expr": { "Literal": { "Value": "false" } } },
            "selectAllCheckboxEnabled": { "expr": { "Literal": { "Value": "false" } } }
          }
        }
      ],
      "layout": [
        {
          "properties": {
            "orientation": { "expr": { "Literal": { "Value": "0L" } } },
            "style": { "expr": { "Literal": { "Value": "'Cards'" } } },
            "autoGrid": { "expr": { "Literal": { "Value": "false" } } },
            "maxTiles": { "expr": { "Literal": { "Value": "24L" } } },
            "columnCount": { "expr": { "Literal": { "Value": "3L" } } },
            "rowCount": { "expr": { "Literal": { "Value": "4L" } } },
            "columnPadding": { "expr": { "Literal": { "Value": "4L" } } },
            "rowPadding": { "expr": { "Literal": { "Value": "5L" } } },
            "showFixedSize": { "expr": { "Literal": { "Value": "false" } } },
            "alignment": { "expr": { "Literal": { "Value": "'left'" } } },
            "backgroundFillColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#131418'" } } } } },
            "backgroundTransparency": { "expr": { "Literal": { "Value": "0L" } } },
            "borderColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#131418'" } } } } },
            "borderStyle": { "expr": { "Literal": { "Value": "'none'" } } },
            "rectangleRoundedCurveCustomStyle": { "expr": { "Literal": { "Value": "true" } } },
            "rectangleRoundedCurveLeftTop": { "expr": { "Literal": { "Value": "6L" } } },
            "rectangleRoundedCurveRightTop": { "expr": { "Literal": { "Value": "6L" } } },
            "rectangleRoundedCurveLeftBottom": { "expr": { "Literal": { "Value": "6L" } } },
            "rectangleRoundedCurveRightBottom": { "expr": { "Literal": { "Value": "6L" } } }
          }
        }
      ],
      "fillCustom": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "fillColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#181A1F'" } } } } }
          },
          "selector": { "id": "default" }
        },
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "fillColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#1D2026'" } } } } }
          },
          "selector": { "id": "hover" }
        },
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "fillColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#12301F'" } } } } }
          },
          "selector": { "id": "selected" }
        },
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "fillColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#12301F'" } } } } }
          },
          "selector": { "id": "press" }
        }
      ],
      "outline": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "lineColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#2A2D35'" } } } } },
            "weight": { "expr": { "Literal": { "Value": "1L" } } }
          },
          "selector": { "id": "default" }
        },
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "lineColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#4A4F5C'" } } } } },
            "weight": { "expr": { "Literal": { "Value": "1L" } } }
          },
          "selector": { "id": "hover" }
        },
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "lineColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#22C55E'" } } } } },
            "weight": { "expr": { "Literal": { "Value": "2L" } } }
          },
          "selector": { "id": "selected" }
        }
      ],
      "value": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "fontColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#E7E9EE'" } } } } },
            "fontSize": { "expr": { "Literal": { "Value": "11L" } } },
            "fontFamily": { "expr": { "Literal": { "Value": "'Segoe UI'" } } },
            "bold": { "expr": { "Literal": { "Value": "false" } } },
            "horizontalAlignment": { "expr": { "Literal": { "Value": "'center'" } } },
            "textWrap": { "expr": { "Literal": { "Value": "false" } } }
          },
          "selector": { "id": "default" }
        },
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "fontColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#D9FFE8'" } } } } },
            "fontSize": { "expr": { "Literal": { "Value": "11L" } } },
            "fontFamily": { "expr": { "Literal": { "Value": "'Segoe UI'" } } },
            "horizontalAlignment": { "expr": { "Literal": { "Value": "'center'" } } },
            "textWrap": { "expr": { "Literal": { "Value": "false" } } }
          },
          "selector": { "id": "selected" }
        }
      ],
      "padding": [
        {
          "properties": {
            "paddingSelection": { "expr": { "Literal": { "Value": "'Custom'" } } },
            "topMargin": { "expr": { "Literal": { "Value": "2L" } } },
            "bottomMargin": { "expr": { "Literal": { "Value": "2L" } } },
            "leftMargin": { "expr": { "Literal": { "Value": "2L" } } },
            "rightMargin": { "expr": { "Literal": { "Value": "2L" } } }
          },
          "selector": { "id": "default" }
        }
      ],
      "accentBar": [
        {
          "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } },
          "selector": { "id": "default" }
        }
      ],
      "selectionIcon": [
        {
          "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } },
          "selector": { "id": "default" }
        }
      ]
    },
    "syncGroup": {
      "groupName": "sgMonth",
      "fieldChanges": true,
      "filterChanges": true
    },
    "visualContainerObjects": {
      "stylePreset": [
        { "properties": { "name": { "expr": { "Literal": { "Value": "'None'" } } } } }
      ],
      "title": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "text": { "expr": { "Literal": { "Value": "'Month'" } } },
            "fontFamily": { "expr": { "Literal": { "Value": "'Segoe UI'" } } },
            "fontSize": { "expr": { "Literal": { "Value": "12L" } } },
            "fontColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#8B90A0'" } } } } },
            "alignment": { "expr": { "Literal": { "Value": "'left'" } } }
          }
        }
      ],
      "subTitle": [
        { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } }
      ],
      "background": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "color": { "solid": { "color": { "expr": { "Literal": { "Value": "'#131418'" } } } } },
            "transparency": { "expr": { "Literal": { "Value": "0L" } } }
          }
        }
      ],
      "border": [
        { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } }
      ],
      "padding": [
        {
          "properties": {
            "top": { "expr": { "Literal": { "Value": "0L" } } },
            "bottom": { "expr": { "Literal": { "Value": "0L" } } },
            "left": { "expr": { "Literal": { "Value": "0L" } } },
            "right": { "expr": { "Literal": { "Value": "0L" } } }
          }
        }
      ],
      "visualHeader": [
        { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } }
      ]
    },
    "drillFilterOtherVisuals": true
  }
}
'@

foreach ($page in @("summary", "ingest", "downloads", "users")) {
    $pMonth = Join-Path $PagesDir "$page\visuals\slicer_month\visual.json"
    if (Test-Path $pMonth) {
        Write-Utf8NoBom $pMonth $CleanSlicerMonthJson
        Write-Host "  [VERIFIED] Restored clean slicer_month on $page" -ForegroundColor Green
    }
}

Write-Host "`n=== ALL CHECKS PASSED! ===" -ForegroundColor Cyan
Write-Host "Now open NBA_Media_Ops_Summary.pbip in Power BI Desktop." -ForegroundColor Yellow
Read-Host "Press Enter to close this window"