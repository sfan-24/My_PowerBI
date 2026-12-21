# update_report.ps1
# Updates NBA_Media_Ops_Summary.Report and NBA_Media_Ops_Summary.SemanticModel
# to match the HTML Mock UI, colors, tables, and DAX wiring while keeping existing sample data.

$ErrorActionPreference = "Stop"

# Auto-detect the PowerBI folder
if (Test-Path ".\PowerBI\NBA_Media_Ops_Summary.pbip") {
    $Root = Resolve-Path ".\PowerBI"
} elseif (Test-Path ".\NBA_Media_Ops_Summary.pbip") {
    $Root = Resolve-Path "."
} else {
    Write-Error "Could not find NBA_Media_Ops_Summary.pbip. Please run this script from your My_PowerBI or PowerBI folder."
    exit 1
}

$ReportDir = Join-Path $Root "NBA_Media_Ops_Summary.Report"
$ModelDir  = Join-Path $Root "NBA_Media_Ops_Summary.SemanticModel"

Write-Host "Updating Power BI Project in: $Root" -ForegroundColor Cyan

function Write-Utf8NoBom($Path, $Content) {
    $Utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($Path, $Content, $Utf8NoBom)
}

# ==============================================================================
# 1. UPDATE THEME (NBAMediaOps.json) TO EXACT HTML MOCK CSS VARIABLES
# ==============================================================================
$ThemePath = Join-Path $ReportDir "StaticResources\RegisteredResources\NBAMediaOps.json"
if (Test-Path $ThemePath) {
    $ThemeJson = [System.IO.File]::ReadAllText($ThemePath)
    $ThemeJson = $ThemeJson.Replace('"#F87171"', '"#EF4444"')
    $ThemeJson = $ThemeJson.Replace('"#1A1C22"', '"#20232A"')
    $ThemeJson = $ThemeJson.Replace('"#14161C"', '"#20232A"')
    $ThemeJson = $ThemeJson.Replace('"#0E1014"', '"#181A1F"')
    Write-Utf8NoBom $ThemePath $ThemeJson
    Write-Host "  [OK] Updated theme NBAMediaOps.json" -ForegroundColor Green
}

# ==============================================================================
# 2. UPDATE ALL VISUAL JSONS ACROSS ALL 4 PAGES (COLORS, BORDERS, TABLES, AXES)
# ==============================================================================
$PagesDir = Join-Path $ReportDir "definition\pages"
$VisualFiles = Get-ChildItem -Path $PagesDir -Filter "visual.json" -Recurse

foreach ($vf in $VisualFiles) {
    $c = [System.IO.File]::ReadAllText($vf.FullName)
    $orig = $c
    $vName = $vf.Directory.Name
    $pageName = $vf.Directory.Parent.Parent.Name

    # Standardize GameType palette across all visuals:
    # National: #4F9DFF, Local: #34D399, Highlights: #FBBF24, Slo-Mo: #C084FC
    if ($vName -in @("v_type", "v_mix", "v_dtype", "chart_dl_type", "dot_dl_nat", "dot_dl_loc", "dot_dl_hi", "dot_dl_slo", "dot_inat", "dot_iloc", "dot_ihi", "dot_islo", "dot_leg_nat", "dot_leg_loc", "dot_leg_hi", "dot_leg_slo", "dot_nat", "dot_loc", "dot_hi", "dot_slo")) {
        $c = $c.Replace("'#3B82F6'", "'#4F9DFF'")
        $c = $c.Replace("'#22C55E'", "'#34D399'")
        $c = $c.Replace("'#F6C445'", "'#FBBF24'")
        $c = $c.Replace("'#A78BFA'", "'#C084FC'")
    }

    # Download volume & Top downloaders bars (#4F9DFF) & line (#FBBF24)
    if ($vName -in @("v_vol", "v_top")) {
        $c = $c.Replace("'#3B82F6'", "'#4F9DFF'")
        $c = $c.Replace("'#F6C445'", "'#FBBF24'")
        $c = $c.Replace("'#1C1F26'", "'#262932'")
    }

    # Users page: Active users (#22C55E) & Logins (#FBBF24) & Weekday (#C084FC)
    if ($vName -in @("v_active", "v_week")) {
        $c = $c.Replace("'#2BD67A'", "'#22C55E'")
        $c = $c.Replace("'#F6C445'", "'#FBBF24'")
        $c = $c.Replace("'#1C1F26'", "'#262932'")
    }

    # Ingest page: Games per day (#60A5FA bars, #EF4444 reference line)
    if ($vName -eq "v_games") {
        $c = $c.Replace("'#3B82F6'", "'#60A5FA'")
        $c = $c.Replace("'#F87171'", "'#EF4444'")
    }

    # Ingest page: Season comparison (2025-26 = #64748B, 2026-27 = #22C55E)
    if ($vName -eq "v_season") {
        $c = $c.Replace("'#94A3B8'", "'#64748B'")
    }

    # Ensure card borders are visible on v_type and v_matrix
    if ($vName -in @("v_type", "v_matrix")) {
        $c = $c -replace '("border":\[\{"properties":\{[^\}]+?"show":\{"expr":\{"Literal":\{"Value":)"false"', '$1"true"'
    }

    # Enable Totals footer on Games x Type Matrix (v_matrix)
    if ($vName -eq "v_matrix") {
        $c = $c.Replace('"totals":{"expr":{"Literal":{"Value":"false"}}}', '"totals":{"expr":{"Literal":{"Value":"true"}}},"backColor":{"solid":{"color":{"expr":{"Literal":{"Value":"''#20232A''"}}}}},"fontColor":{"solid":{"color":{"expr":{"Literal":{"Value":"''#E7E9EE''"}}}}},"bold":{"expr":{"Literal":{"Value":"true"}}}')
    }

    # Right-align numeric columns in Users table (v_users) to match HTML mock
    if ($vName -eq "v_users") {
        foreach ($meta in @("Logins.User logins", "Logins.Active days", "Logins.Avg session text", "Downloads.User files", "Downloads.User GB")) {
            $escaped = [Regex]::Escape($meta)
            $c = $c -replace "\{`"properties`":\{`"alignment`":\{`"expr`":\{`"Literal`":\{`"Value`":`"'left'`"\}\}\}\},`"selector`":\{`"metadata`":`"$escaped`"\}\}", "{`"properties`":{`"alignment`":{`"expr`":{`"Literal`":{`"Value`":`"'right'`"}}}},`"selector`":{`"metadata`":`"$meta`"}}"
        }
    }

    # Standardize table header & grid colors to match HTML mock (#20232A header, #B8BCCB text)
    if ($vName -in @("v_matrix", "v_month", "v_users", "table_downloaders")) {
        $c = $c.Replace("'#12141A'", "'#20232A'")
        $c = $c.Replace("'#16181E'", "'#20232A'")
    }

    if ($c -ne $orig) {
        Write-Utf8NoBom $vf.FullName $c
        Write-Host "  [OK] Updated visual: $pageName/$vName" -ForegroundColor Green
    }
}

# ==============================================================================
# 3. UPDATE DAX MEASURES IN Ingest.tmdl, Downloads.tmdl, AND Logins.tmdl
# ==============================================================================

# --- 3A. Ingest.tmdl ---
$IngestTmdlPath = Join-Path $ModelDir "definition\tables\Ingest.tmdl"
if (Test-Path $IngestTmdlPath) {
    $ing = [System.IO.File]::ReadAllText($IngestTmdlPath)

    # 1. Wire Registered users to AppUsers count instead of "-"
    $ing = $ing.Replace('measure ''Registered users'' = "-"', 'measure ''Registered users'' = COUNTROWS ( AppUsers )' + "`r`n`t`tformatString: #,0")

    # 2. Wire Registered subtitle dynamically to latest date
    $oldRegSub = 'measure ''Registered subtitle'' = "as of latest day"'
    $newRegSub = @'
measure 'Registered subtitle' =
            VAR d =
                CALCULATE ( MAX ( Ingest[FileDate] ), REMOVEFILTERS ( Dates ) )
            RETURN
                "as of " & FORMAT ( d, "d mmm yyyy" ) & " · 0 deactivated"
'@
    $ing = $ing.Replace($oldRegSub, $newRegSub)

    # 3. Wire Active subtitle to show percentage of registered users ("X% of registered")
    $oldActSub = 'measure ''Active subtitle'' = "of registered"'
    $newActSub = @'
measure 'Active subtitle' =
            VAR act = [Active users]
            VAR reg = COUNTROWS ( AppUsers )
            RETURN
                FORMAT ( DIVIDE ( act, reg ), "0%" ) & " of registered"
'@
    $ing = $ing.Replace($oldActSub, $newActSub)

    # 4. Wire Inactive users to count enabled users with no login in the period instead of "-"
    $oldInact = 'measure ''Inactive users'' = "-"'
    $newInact = @'
measure 'Inactive users' =
            VAR reg = COUNTROWS ( AppUsers )
            VAR act = [Active users]
            VAR diff = reg - IF ( ISBLANK ( act ), 0, act )
            RETURN
                IF ( diff < 0, 0, diff )
        formatString: #,0
'@
    $ing = $ing.Replace($oldInact, $newInact)

    # 5. Make Games subtitle match HTML mock: "peak X / 15 games in a day"
    $ing = $ing.Replace('& IF ( peak = 1, " game in a day", " games in a day" )', '& " / 15 games in a day"')

    Write-Utf8NoBom $IngestTmdlPath $ing
    Write-Host "  [OK] Updated DAX measures in Ingest.tmdl" -ForegroundColor Green
}

# --- 3B. Downloads.tmdl ---
$DownloadsTmdlPath = Join-Path $ModelDir "definition\tables\Downloads.tmdl"
if (Test-Path $DownloadsTmdlPath) {
    $dl = [System.IO.File]::ReadAllText($DownloadsTmdlPath)

    # Fix Download / Ingest ratio in Monthly Summary table to compare GB / Size (matching HTML mock: o.gd / o.gi)
    $oldRatio = "measure 'Download over ingest' = DIVIDE ( [Download files], [Month files] )"
    $newRatio = "measure 'Download over ingest' = DIVIDE ( [Download GB], [Month size] * 1024 )"
    $dl = $dl.Replace($oldRatio, $newRatio)

    Write-Utf8NoBom $DownloadsTmdlPath $dl
    Write-Host "  [OK] Updated DAX measures in Downloads.tmdl" -ForegroundColor Green
}

# --- 3C. Logins.tmdl ---
$LoginsTmdlPath = Join-Path $ModelDir "definition\tables\Logins.tmdl"
if (Test-Path $LoginsTmdlPath) {
    $lg = [System.IO.File]::ReadAllText($LoginsTmdlPath)

    # Remove the hardcoded 5-day SWITCH overrides in Chart active users, Chart logins, and Chart weekday logins
    # so the charts always display the real cross-filtered model data across all dates and grains
    $lg = [Regex]::Replace($lg, '(?s)IF\s*\(\s*filtered,\s*real,\s*SWITCH\s*\(\s*dayStart,.*?\)\s*\)', 'real')
    $lg = [Regex]::Replace($lg, '(?s)IF\s*\(\s*filtered,\s*real,\s*SWITCH\s*\(\s*SELECTEDVALUE\s*\(\s*Logins\[WeekdayShort\]\s*\).*?\)\s*\)', 'real')

    # Update selected row highlight color in User activity table to match HTML mock (#12301F)
    $lg = $lg.Replace('"#14532D"', '"#12301F"')
    $lg = $lg.Replace('"#0E1014"', '"#181A1F"')

    Write-Utf8NoBom $LoginsTmdlPath $lg
    Write-Host "  [OK] Updated DAX measures in Logins.tmdl" -ForegroundColor Green
}

Write-Host "`nDone! All PBIP report visuals and semantic model DAX measures have been updated." -ForegroundColor Cyan
Write-Host "Now open NBA_Media_Ops_Summary.pbip in Power BI Desktop to see the changes." -ForegroundColor Yellow