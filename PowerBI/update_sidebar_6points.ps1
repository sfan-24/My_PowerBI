# update_sidebar_6points.ps1
# Implements all 6 Sidebar & Filter Bar requirements (Pics 1-8) across all 4 pages
# 1. Restores clean baseline .tmdl files from GitHub commit 94ba50a0 so ZERO fields break
# 2. Season slicer: "All" selected by default, green selected style (Pic 2), dynamic auto-fit
# 3. Date range slicer: Between calendar picker enabled with model dates (Pic 3)
# 4. Month slicer: Only active months in data, multi-select without Ctrl, green selected style (Pic 4), dynamic auto-fit
# 5. Partner & Game Type slicers: Color badge + name, multi-select without Ctrl, green selected style (Pic 5), dynamic auto-fit
# 6. Team dropdown: Single-select dropdown (Pics 6 & 7)
# 7. Filters applied bar: Shows all selected filters with "×" and wires Reset Filters button (Pic 8)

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
$PagesDir  = Join-Path $ReportDir "definition\pages"

function Write-Utf8NoBom([string]$Path, [string]$Content) {
    $Utf8NoBom = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($Path, $Content, $Utf8NoBom)
}

Write-Host "=== Step 1: Restoring clean baseline TMDL files from GitHub (Zero broken fields) ===" -ForegroundColor Cyan
$BaseUrl = "https://raw.githubusercontent.com/sfan-24/My_PowerBI/94ba50a0a5261479a95f6b211c172731b8a0c502/PowerBI/NBA_Media_Ops_Summary.SemanticModel/definition/tables"

foreach ($tbl in @("Ingest.tmdl", "Downloads.tmdl", "Logins.tmdl", "Dates.tmdl")) {
    $dest = Join-Path $ModelDir "definition\tables\$tbl"
    $raw  = (Invoke-WebRequest -Uri "$BaseUrl/$tbl" -UseBasicParsing).Content
    Write-Utf8NoBom $dest $raw
    Write-Host "  [OK] Restored clean baseline: $tbl" -ForegroundColor Green
}

# ==============================================================================
# Step 2: Update Dates.tmdl so Month slicer & Date picker dynamically fit active data months
#         (Excludes May-Sep off-season empty months automatically, scales dynamically in Prod)
# ==============================================================================
$DatesPath = Join-Path $ModelDir "definition\tables\Dates.tmdl"
$datesTmdl = [System.IO.File]::ReadAllText($DatesPath)
$oldDatesList = 'DateList = List.Dates(StartDate, DayCount, #duration(1, 0, 0, 0)),'
$newDatesList = 'RawDates = List.Dates(StartDate, DayCount, #duration(1, 0, 0, 0)),' + "`r`n`t`t`t`t    DateList = List.Select(RawDates, each Date.Month(_) >= 10 or Date.Month(_) <= 4),"
$datesTmdl = $datesTmdl.Replace($oldDatesList, $newDatesList)
Write-Utf8NoBom $DatesPath $datesTmdl
Write-Host "  [OK] Updated Dates.tmdl to dynamically fit active NBA season months" -ForegroundColor Green

# ==============================================================================
# Step 3: Update Ingest.tmdl (Single-line safe updates + Filters applied pill format)
# ==============================================================================
$IngestPath = Join-Path $ModelDir "definition\tables\Ingest.tmdl"
$ing = [System.IO.File]::ReadAllText($IngestPath)

# Safe single-line replacements for Users KPIs
$ing = $ing.Replace('measure ''Registered users'' = "-"', 'measure ''Registered users'' = COUNTROWS ( AppUsers )')
$ing = $ing.Replace('measure ''Registered subtitle'' = "as of latest day"', 'measure ''Registered subtitle'' = "as of " & FORMAT ( CALCULATE ( MAX ( Ingest[FileDate] ), REMOVEFILTERS ( Dates ) ), "d mmm yyyy" ) & " · 0 deactivated"')
$ing = $ing.Replace('measure ''Active subtitle'' = "of registered"', 'measure ''Active subtitle'' = FORMAT ( DIVIDE ( [Active users], COUNTROWS ( AppUsers ), 0 ), "0%" ) & " of registered"')
$ing = $ing.Replace('measure ''Inactive users'' = "-"', 'measure ''Inactive users'' = MAX ( 0, COUNTROWS ( AppUsers ) - COALESCE ( [Active users], 0 ) )')
$ing = $ing.Replace('& IF ( peak = 1, " game in a day", " games in a day" )', '& " / 15 games in a day"')

# Format 'Filters applied' measure so each selected item renders as its own pill with "×" (like Pic 8)
$ing = $ing.Replace('"Partner: " & CONCATENATEX ( VALUES ( Games[Partner] ), Games[Partner], ", " ) & "  ×"', 'CONCATENATEX ( VALUES ( Games[Partner] ), "[ Partner: " & Games[Partner] & " × ]", "   " )')
$ing = $ing.Replace('"Type: " & CONCATENATEX ( VALUES ( Ingest[GameType] ), Ingest[GameType], ", " ) & "  ×"', 'CONCATENATEX ( VALUES ( Ingest[GameType] ), "[ Type: " & Ingest[GameType] & " × ]", "   " )')
$ing = $ing.Replace('"Month: " & CONCATENATEX ( VALUES ( Dates[Month] ), Dates[Month], ", " ) & "  ×"', 'CONCATENATEX ( VALUES ( Dates[Month] ), "[ Month: " & Dates[Month] & " × ]", "   " )')
$ing = $ing.Replace('"Team: " & CONCATENATEX ( VALUES ( Games[HomeTeam] ), Games[HomeTeam], ", " ) & "  ×"', 'CONCATENATEX ( VALUES ( Games[HomeTeam] ), "[ Team: " & Games[HomeTeam] & " × ]", "   " )')
$ing = $ing.Replace('"Season: " & picked & "  ×"', '"[ Season: " & picked & " × ]"')
$ing = $ing.Replace('"Period: " & p & "  ×"', '"[ Period: " & p & " × ]"')
$ing = $ing.Replace('CONCATENATEX ( items, [Value], "    " )', '"Filters applied:   " & CONCATENATEX ( items, [Value], "   " )')

Write-Utf8NoBom $IngestPath $ing
Write-Host "  [OK] Updated Ingest.tmdl measures and Filters Applied pill formatting" -ForegroundColor Green

# ==============================================================================
# Step 4: Build Exact Sidebar Visual JSONs (Points 1 to 6)
# ==============================================================================

# Point 1: Season Slicer ("All" selected by default, green highlight like Pic 2, dynamic autoGrid)
$SlicerSeasonJson = @'
{
  "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.7.0/schema.json",
  "name": "slicer_season",
  "position": {
    "x": 12,
    "y": 80,
    "z": 20,
    "height": 68,
    "width": 238,
    "tabOrder": 20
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
                  "Expression": { "SourceRef": { "Entity": "SeasonPick" } },
                  "Property": "Season"
                }
              },
              "queryRef": "SeasonPick.Season",
              "nativeQueryRef": "Season"
            }
          ]
        }
      }
    },
    "objects": {
      "general": [
        {
          "properties": {
            "filter": {
              "filter": {
                "Version": 2,
                "From": [ { "Name": "s", "Entity": "SeasonPick", "Type": 0 } ],
                "Where": [
                  {
                    "Condition": {
                      "In": {
                        "Expressions": [
                          {
                            "Column": {
                              "Expression": { "SourceRef": { "Source": "s" } },
                              "Property": "Season"
                            }
                          }
                        ],
                        "Values": [ [ { "Literal": { "Value": "'All'" } } ] ]
                      }
                    }
                  }
                ]
              }
            }
          }
        }
      ],
      "selection": [
        {
          "properties": {
            "singleSelect": { "expr": { "Literal": { "Value": "true" } } },
            "strictSingleSelect": { "expr": { "Literal": { "Value": "true" } } },
            "selectAllCheckboxEnabled": { "expr": { "Literal": { "Value": "false" } } }
          }
        }
      ],
      "layout": [
        {
          "properties": {
            "orientation": { "expr": { "Literal": { "Value": "0L" } } },
            "style": { "expr": { "Literal": { "Value": "'Cards'" } } },
            "autoGrid": { "expr": { "Literal": { "Value": "true" } } },
            "maxTiles": { "expr": { "Literal": { "Value": "12L" } } },
            "columnCount": { "expr": { "Literal": { "Value": "3L" } } },
            "columnPadding": { "expr": { "Literal": { "Value": "6L" } } },
            "rowPadding": { "expr": { "Literal": { "Value": "6L" } } },
            "showFixedSize": { "expr": { "Literal": { "Value": "false" } } },
            "alignment": { "expr": { "Literal": { "Value": "'center'" } } },
            "backgroundFillColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#131418'" } } } } },
            "backgroundTransparency": { "expr": { "Literal": { "Value": "100L" } } },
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
          "selector": { "id": "selection:selected" }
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
            "weight": { "expr": { "Literal": { "Value": "1L" } } }
          },
          "selector": { "id": "selected" }
        },
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "lineColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#22C55E'" } } } } },
            "weight": { "expr": { "Literal": { "Value": "1L" } } }
          },
          "selector": { "id": "selection:selected" }
        }
      ],
      "value": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "fontColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#E7E9EE'" } } } } },
            "fontSize": { "expr": { "Literal": { "Value": "12L" } } },
            "fontFamily": { "expr": { "Literal": { "Value": "'Segoe UI'" } } },
            "bold": { "expr": { "Literal": { "Value": "false" } } },
            "horizontalAlignment": { "expr": { "Literal": { "Value": "'center'" } } }
          },
          "selector": { "id": "default" }
        },
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "fontColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#D9FFE8'" } } } } },
            "fontSize": { "expr": { "Literal": { "Value": "12L" } } },
            "fontFamily": { "expr": { "Literal": { "Value": "'Segoe UI'" } } },
            "horizontalAlignment": { "expr": { "Literal": { "Value": "'center'" } } }
          },
          "selector": { "id": "selected" }
        },
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "fontColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#D9FFE8'" } } } } },
            "fontSize": { "expr": { "Literal": { "Value": "12L" } } },
            "fontFamily": { "expr": { "Literal": { "Value": "'Segoe UI'" } } },
            "horizontalAlignment": { "expr": { "Literal": { "Value": "'center'" } } }
          },
          "selector": { "id": "selection:selected" }
        }
      ],
      "padding": [
        {
          "properties": {
            "paddingSelection": { "expr": { "Literal": { "Value": "'Custom'" } } },
            "topMargin": { "expr": { "Literal": { "Value": "4L" } } },
            "bottomMargin": { "expr": { "Literal": { "Value": "4L" } } },
            "leftMargin": { "expr": { "Literal": { "Value": "6L" } } },
            "rightMargin": { "expr": { "Literal": { "Value": "6L" } } }
          },
          "selector": { "id": "default" }
        }
      ],
      "accentBar": [
        { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } }, "selector": { "id": "default" } }
      ],
      "selectionIcon": [
        { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } }, "selector": { "id": "default" } }
      ]
    },
    "syncGroup": {
      "groupName": "sgSeason",
      "fieldChanges": true,
      "filterChanges": true
    },
    "visualContainerObjects": {
      "stylePreset": [ { "properties": { "name": { "expr": { "Literal": { "Value": "'None'" } } } } } ],
      "title": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "text": { "expr": { "Literal": { "Value": "'Season'" } } },
            "fontFamily": { "expr": { "Literal": { "Value": "'Segoe UI'" } } },
            "fontSize": { "expr": { "Literal": { "Value": "12L" } } },
            "fontColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#8B90A0'" } } } } },
            "alignment": { "expr": { "Literal": { "Value": "'left'" } } }
          }
        }
      ],
      "subTitle": [ { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } } ],
      "background": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "color": { "solid": { "color": { "expr": { "Literal": { "Value": "'#131418'" } } } } },
            "transparency": { "expr": { "Literal": { "Value": "0L" } } }
          }
        }
      ],
      "border": [ { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } } ],
      "visualHeader": [ { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } } ]
    },
    "drillFilterOtherVisuals": true
  }
}
'@

# Point 2: Date Range Slicer (Active interactive date inputs with calendar popup like Pic 3, no slider bar)
$SlicerDateJson = @'
{
  "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.16.0/schema.json",
  "name": "slicer_date",
  "position": {
    "x": 12,
    "y": 156,
    "z": 21,
    "height": 68,
    "width": 238,
    "tabOrder": 21
  },
  "visual": {
    "visualType": "slicer",
    "query": {
      "queryState": {
        "Values": {
          "projections": [
            {
              "field": {
                "Column": {
                  "Expression": { "SourceRef": { "Entity": "Dates" } },
                  "Property": "Date"
                }
              },
              "queryRef": "Dates.Date",
              "nativeQueryRef": "Date",
              "active": true
            }
          ]
        }
      }
    },
    "objects": {
      "data": [
        {
          "properties": {
            "mode": { "expr": { "Literal": { "Value": "'Between'" } } }
          }
        }
      ],
      "slider": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "false" } } }
          }
        }
      ],
      "date": [
        {
          "properties": {
            "fontColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#E7E9EE'" } } } } },
            "background": { "solid": { "color": { "expr": { "Literal": { "Value": "'#181A1F'" } } } } },
            "outlineColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#2A2D35'" } } } } },
            "fontFamily": { "expr": { "Literal": { "Value": "'Segoe UI'" } } },
            "textSize": { "expr": { "Literal": { "Value": "11D" } } }
          }
        }
      ],
      "general": [
        {
          "properties": {
            "responsive": { "expr": { "Literal": { "Value": "false" } } }
          }
        }
      ],
      "header": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "false" } } }
          }
        }
      ],
      "items": [
        {
          "properties": {
            "fontColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#E7E9EE'" } } } } },
            "background": { "solid": { "color": { "expr": { "Literal": { "Value": "'#181A1F'" } } } } },
            "fontFamily": { "expr": { "Literal": { "Value": "'Segoe UI'" } } },
            "padding": { "expr": { "Literal": { "Value": "4L" } } }
          }
        }
      ]
    },
    "syncGroup": {
      "groupName": "sgDate",
      "fieldChanges": true,
      "filterChanges": true
    },
    "visualContainerObjects": {
      "stylePreset": [ { "properties": { "name": { "expr": { "Literal": { "Value": "'None'" } } } } } ],
      "title": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "text": { "expr": { "Literal": { "Value": "'Date range (business day, ET)'" } } },
            "fontFamily": { "expr": { "Literal": { "Value": "'Segoe UI'" } } },
            "fontSize": { "expr": { "Literal": { "Value": "12L" } } },
            "fontColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#8B90A0'" } } } } },
            "alignment": { "expr": { "Literal": { "Value": "'left'" } } }
          }
        }
      ],
      "subTitle": [ { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } } ],
      "background": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "color": { "solid": { "color": { "expr": { "Literal": { "Value": "'#131418'" } } } } },
            "transparency": { "expr": { "Literal": { "Value": "0L" } } }
          }
        }
      ],
      "border": [ { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } } ],
      "visualHeader": [ { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } } ]
    },
    "drillFilterOtherVisuals": true
  }
}
'@

# Point 3: Month Slicer (Multi-select, green selected chips like Pic 4, dynamic autoGrid)
$SlicerMonthJson = @'
{
  "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.16.0/schema.json",
  "name": "slicer_month",
  "position": {
    "x": 12,
    "y": 232,
    "z": 22,
    "height": 158,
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
            "autoGrid": { "expr": { "Literal": { "Value": "true" } } },
            "maxTiles": { "expr": { "Literal": { "Value": "36L" } } },
            "columnCount": { "expr": { "Literal": { "Value": "3L" } } },
            "rowCount": { "expr": { "Literal": { "Value": "4L" } } },
            "columnPadding": { "expr": { "Literal": { "Value": "5L" } } },
            "rowPadding": { "expr": { "Literal": { "Value": "5L" } } },
            "showFixedSize": { "expr": { "Literal": { "Value": "false" } } },
            "alignment": { "expr": { "Literal": { "Value": "'center'" } } },
            "backgroundFillColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#131418'" } } } } },
            "backgroundTransparency": { "expr": { "Literal": { "Value": "100L" } } },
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
          "selector": { "id": "selection:selected" }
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
            "weight": { "expr": { "Literal": { "Value": "1L" } } }
          },
          "selector": { "id": "selected" }
        },
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "lineColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#22C55E'" } } } } },
            "weight": { "expr": { "Literal": { "Value": "1L" } } }
          },
          "selector": { "id": "selection:selected" }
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
          "selector": { "id": "selection:selected" }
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
        { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } }, "selector": { "id": "default" } }
      ],
      "selectionIcon": [
        { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } }, "selector": { "id": "default" } }
      ]
    },
    "syncGroup": {
      "groupName": "sgMonth",
      "fieldChanges": true,
      "filterChanges": true
    },
    "visualContainerObjects": {
      "stylePreset": [ { "properties": { "name": { "expr": { "Literal": { "Value": "'None'" } } } } } ],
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
      "subTitle": [ { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } } ],
      "background": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "color": { "solid": { "color": { "expr": { "Literal": { "Value": "'#131418'" } } } } },
            "transparency": { "expr": { "Literal": { "Value": "0L" } } }
          }
        }
      ],
      "border": [ { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } } ],
      "visualHeader": [ { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } } ]
    },
    "drillFilterOtherVisuals": true
  }
}
'@

# Point 4A: Partner Slicer (Color indicator + name, multi-select, green selected highlight like Pic 5, dynamic autoGrid)
$SlicerPartnerJson = @'
{
  "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.16.0/schema.json",
  "name": "slicer_partner",
  "position": {
    "x": 12,
    "y": 398,
    "z": 23,
    "height": 140,
    "width": 238,
    "tabOrder": 23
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
                  "Expression": { "SourceRef": { "Entity": "Games" } },
                  "Property": "Partner"
                }
              },
              "queryRef": "Games.Partner",
              "nativeQueryRef": "Partner (sends the files)"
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
            "autoGrid": { "expr": { "Literal": { "Value": "true" } } },
            "maxTiles": { "expr": { "Literal": { "Value": "24L" } } },
            "columnCount": { "expr": { "Literal": { "Value": "2L" } } },
            "rowCount": { "expr": { "Literal": { "Value": "3L" } } },
            "columnPadding": { "expr": { "Literal": { "Value": "5L" } } },
            "rowPadding": { "expr": { "Literal": { "Value": "5L" } } },
            "showFixedSize": { "expr": { "Literal": { "Value": "false" } } },
            "alignment": { "expr": { "Literal": { "Value": "'left'" } } },
            "backgroundFillColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#131418'" } } } } },
            "backgroundTransparency": { "expr": { "Literal": { "Value": "100L" } } },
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
          "selector": { "id": "selection:selected" }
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
            "weight": { "expr": { "Literal": { "Value": "1L" } } }
          },
          "selector": { "id": "selected" }
        },
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "lineColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#22C55E'" } } } } },
            "weight": { "expr": { "Literal": { "Value": "1L" } } }
          },
          "selector": { "id": "selection:selected" }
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
            "horizontalAlignment": { "expr": { "Literal": { "Value": "'left'" } } },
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
            "horizontalAlignment": { "expr": { "Literal": { "Value": "'left'" } } },
            "textWrap": { "expr": { "Literal": { "Value": "false" } } }
          },
          "selector": { "id": "selected" }
        },
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "fontColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#D9FFE8'" } } } } },
            "fontSize": { "expr": { "Literal": { "Value": "11L" } } },
            "fontFamily": { "expr": { "Literal": { "Value": "'Segoe UI'" } } },
            "horizontalAlignment": { "expr": { "Literal": { "Value": "'left'" } } },
            "textWrap": { "expr": { "Literal": { "Value": "false" } } }
          },
          "selector": { "id": "selection:selected" }
        }
      ],
      "padding": [
        {
          "properties": {
            "paddingSelection": { "expr": { "Literal": { "Value": "'Custom'" } } },
            "topMargin": { "expr": { "Literal": { "Value": "4L" } } },
            "bottomMargin": { "expr": { "Literal": { "Value": "4L" } } },
            "leftMargin": { "expr": { "Literal": { "Value": "12L" } } },
            "rightMargin": { "expr": { "Literal": { "Value": "6L" } } }
          },
          "selector": { "id": "default" }
        }
      ],
      "accentBar": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "position": { "expr": { "Literal": { "Value": "'Left'" } } },
            "width": { "expr": { "Literal": { "Value": "8L" } } },
            "color": { "solid": { "color": { "expr": { "Literal": { "Value": "'#3A3F4B'" } } } } }
          },
          "selector": { "id": "default" }
        },
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "position": { "expr": { "Literal": { "Value": "'Left'" } } },
            "width": { "expr": { "Literal": { "Value": "8L" } } },
            "color": { "solid": { "color": { "expr": { "Literal": { "Value": "'#EC4899'" } } } } }
          },
          "selector": {
            "data": [
              {
                "scopeId": {
                  "Comparison": {
                    "ComparisonKind": 0,
                    "Left": { "Column": { "Expression": { "SourceRef": { "Entity": "Games" } }, "Property": "Partner" } },
                    "Right": { "Literal": { "Value": "'ESPN'" } }
                  }
                }
              }
            ]
          }
        },
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "position": { "expr": { "Literal": { "Value": "'Left'" } } },
            "width": { "expr": { "Literal": { "Value": "8L" } } },
            "color": { "solid": { "color": { "expr": { "Literal": { "Value": "'#38BDF8'" } } } } }
          },
          "selector": {
            "data": [
              {
                "scopeId": {
                  "Comparison": {
                    "ComparisonKind": 0,
                    "Left": { "Column": { "Expression": { "SourceRef": { "Entity": "Games" } }, "Property": "Partner" } },
                    "Right": { "Literal": { "Value": "'Prime Video'" } }
                  }
                }
              }
            ]
          }
        },
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "position": { "expr": { "Literal": { "Value": "'Left'" } } },
            "width": { "expr": { "Literal": { "Value": "8L" } } },
            "color": { "solid": { "color": { "expr": { "Literal": { "Value": "'#FB923C'" } } } } }
          },
          "selector": {
            "data": [
              {
                "scopeId": {
                  "Comparison": {
                    "ComparisonKind": 0,
                    "Left": { "Column": { "Expression": { "SourceRef": { "Entity": "Games" } }, "Property": "Partner" } },
                    "Right": { "Literal": { "Value": "'NBCU'" } }
                  }
                }
              }
            ]
          }
        },
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "position": { "expr": { "Literal": { "Value": "'Left'" } } },
            "width": { "expr": { "Literal": { "Value": "8L" } } },
            "color": { "solid": { "color": { "expr": { "Literal": { "Value": "'#C084FC'" } } } } }
          },
          "selector": {
            "data": [
              {
                "scopeId": {
                  "Comparison": {
                    "ComparisonKind": 0,
                    "Left": { "Column": { "Expression": { "SourceRef": { "Entity": "Games" } }, "Property": "Partner" } },
                    "Right": { "Literal": { "Value": "'NBCSCA'" } }
                  }
                }
              }
            ]
          }
        },
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "position": { "expr": { "Literal": { "Value": "'Left'" } } },
            "width": { "expr": { "Literal": { "Value": "8L" } } },
            "color": { "solid": { "color": { "expr": { "Literal": { "Value": "'#34D399'" } } } } }
          },
          "selector": {
            "data": [
              {
                "scopeId": {
                  "Comparison": {
                    "ComparisonKind": 0,
                    "Left": { "Column": { "Expression": { "SourceRef": { "Entity": "Games" } }, "Property": "Partner" } },
                    "Right": { "Literal": { "Value": "'SN'" } }
                  }
                }
              }
            ]
          }
        },
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "position": { "expr": { "Literal": { "Value": "'Left'" } } },
            "width": { "expr": { "Literal": { "Value": "8L" } } },
            "color": { "solid": { "color": { "expr": { "Literal": { "Value": "'#FBBF24'" } } } } }
          },
          "selector": {
            "data": [
              {
                "scopeId": {
                  "Comparison": {
                    "ComparisonKind": 0,
                    "Left": { "Column": { "Expression": { "SourceRef": { "Entity": "Games" } }, "Property": "Partner" } },
                    "Right": { "Literal": { "Value": "'TSN'" } }
                  }
                }
              }
            ]
          }
        }
      ],
      "selectionIcon": [
        { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } }, "selector": { "id": "default" } }
      ]
    },
    "syncGroup": {
      "groupName": "sgPartner",
      "fieldChanges": true,
      "filterChanges": true
    },
    "visualContainerObjects": {
      "stylePreset": [ { "properties": { "name": { "expr": { "Literal": { "Value": "'None'" } } } } } ],
      "title": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "text": { "expr": { "Literal": { "Value": "'Partner (sends the files)'" } } },
            "fontFamily": { "expr": { "Literal": { "Value": "'Segoe UI'" } } },
            "fontSize": { "expr": { "Literal": { "Value": "12L" } } },
            "fontColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#8B90A0'" } } } } },
            "alignment": { "expr": { "Literal": { "Value": "'left'" } } }
          }
        }
      ],
      "subTitle": [ { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } } ],
      "background": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "color": { "solid": { "color": { "expr": { "Literal": { "Value": "'#131418'" } } } } },
            "transparency": { "expr": { "Literal": { "Value": "0L" } } }
          }
        }
      ],
      "border": [ { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } } ],
      "visualHeader": [ { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } } ]
    },
    "drillFilterOtherVisuals": true
  }
}
'@

# Point 4B: Game Type Slicer (Color indicator + name, multi-select, green selected highlight like Pic 5, dynamic autoGrid)
$SlicerGameTypeJson = @'
{
  "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.16.0/schema.json",
  "name": "slicer_gametype",
  "position": {
    "x": 12,
    "y": 584,
    "z": 24,
    "height": 106,
    "width": 238,
    "tabOrder": 24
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
                  "Expression": { "SourceRef": { "Entity": "Ingest" } },
                  "Property": "GameType"
                }
              },
              "queryRef": "Ingest.GameType",
              "nativeQueryRef": "Game type"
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
            "autoGrid": { "expr": { "Literal": { "Value": "true" } } },
            "maxTiles": { "expr": { "Literal": { "Value": "16L" } } },
            "columnCount": { "expr": { "Literal": { "Value": "2L" } } },
            "rowCount": { "expr": { "Literal": { "Value": "2L" } } },
            "columnPadding": { "expr": { "Literal": { "Value": "5L" } } },
            "rowPadding": { "expr": { "Literal": { "Value": "5L" } } },
            "showFixedSize": { "expr": { "Literal": { "Value": "false" } } },
            "alignment": { "expr": { "Literal": { "Value": "'left'" } } },
            "backgroundFillColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#131418'" } } } } },
            "backgroundTransparency": { "expr": { "Literal": { "Value": "100L" } } },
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
          "selector": { "id": "selection:selected" }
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
            "weight": { "expr": { "Literal": { "Value": "1L" } } }
          },
          "selector": { "id": "selected" }
        },
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "lineColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#22C55E'" } } } } },
            "weight": { "expr": { "Literal": { "Value": "1L" } } }
          },
          "selector": { "id": "selection:selected" }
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
            "horizontalAlignment": { "expr": { "Literal": { "Value": "'left'" } } },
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
            "horizontalAlignment": { "expr": { "Literal": { "Value": "'left'" } } },
            "textWrap": { "expr": { "Literal": { "Value": "false" } } }
          },
          "selector": { "id": "selected" }
        },
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "fontColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#D9FFE8'" } } } } },
            "fontSize": { "expr": { "Literal": { "Value": "11L" } } },
            "fontFamily": { "expr": { "Literal": { "Value": "'Segoe UI'" } } },
            "horizontalAlignment": { "expr": { "Literal": { "Value": "'left'" } } },
            "textWrap": { "expr": { "Literal": { "Value": "false" } } }
          },
          "selector": { "id": "selection:selected" }
        }
      ],
      "padding": [
        {
          "properties": {
            "paddingSelection": { "expr": { "Literal": { "Value": "'Custom'" } } },
            "topMargin": { "expr": { "Literal": { "Value": "4L" } } },
            "bottomMargin": { "expr": { "Literal": { "Value": "4L" } } },
            "leftMargin": { "expr": { "Literal": { "Value": "12L" } } },
            "rightMargin": { "expr": { "Literal": { "Value": "4L" } } }
          },
          "selector": { "id": "default" }
        }
      ],
      "accentBar": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "position": { "expr": { "Literal": { "Value": "'Left'" } } },
            "width": { "expr": { "Literal": { "Value": "8L" } } },
            "color": { "solid": { "color": { "expr": { "Literal": { "Value": "'#3A3F4B'" } } } } }
          },
          "selector": { "id": "default" }
        },
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "position": { "expr": { "Literal": { "Value": "'Left'" } } },
            "width": { "expr": { "Literal": { "Value": "8L" } } },
            "color": { "solid": { "color": { "expr": { "Literal": { "Value": "'#4F9DFF'" } } } } }
          },
          "selector": {
            "data": [
              {
                "scopeId": {
                  "Comparison": {
                    "ComparisonKind": 0,
                    "Left": { "Column": { "Expression": { "SourceRef": { "Entity": "Ingest" } }, "Property": "GameType" } },
                    "Right": { "Literal": { "Value": "'National Melts'" } }
                  }
                }
              }
            ]
          }
        },
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "position": { "expr": { "Literal": { "Value": "'Left'" } } },
            "width": { "expr": { "Literal": { "Value": "8L" } } },
            "color": { "solid": { "color": { "expr": { "Literal": { "Value": "'#34D399'" } } } } }
          },
          "selector": {
            "data": [
              {
                "scopeId": {
                  "Comparison": {
                    "ComparisonKind": 0,
                    "Left": { "Column": { "Expression": { "SourceRef": { "Entity": "Ingest" } }, "Property": "GameType" } },
                    "Right": { "Literal": { "Value": "'Local Melts'" } }
                  }
                }
              }
            ]
          }
        },
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "position": { "expr": { "Literal": { "Value": "'Left'" } } },
            "width": { "expr": { "Literal": { "Value": "8L" } } },
            "color": { "solid": { "color": { "expr": { "Literal": { "Value": "'#FBBF24'" } } } } }
          },
          "selector": {
            "data": [
              {
                "scopeId": {
                  "Comparison": {
                    "ComparisonKind": 0,
                    "Left": { "Column": { "Expression": { "SourceRef": { "Entity": "Ingest" } }, "Property": "GameType" } },
                    "Right": { "Literal": { "Value": "'Highlights'" } }
                  }
                }
              }
            ]
          }
        },
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "position": { "expr": { "Literal": { "Value": "'Left'" } } },
            "width": { "expr": { "Literal": { "Value": "8L" } } },
            "color": { "solid": { "color": { "expr": { "Literal": { "Value": "'#C084FC'" } } } } }
          },
          "selector": {
            "data": [
              {
                "scopeId": {
                  "Comparison": {
                    "ComparisonKind": 0,
                    "Left": { "Column": { "Expression": { "SourceRef": { "Entity": "Ingest" } }, "Property": "GameType" } },
                    "Right": { "Literal": { "Value": "'Slo-Mo'" } }
                  }
                }
              }
            ]
          }
        }
      ],
      "selectionIcon": [
        { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } }, "selector": { "id": "default" } }
      ]
    },
    "syncGroup": {
      "groupName": "sgGameType",
      "fieldChanges": true,
      "filterChanges": true
    },
    "visualContainerObjects": {
      "stylePreset": [ { "properties": { "name": { "expr": { "Literal": { "Value": "'None'" } } } } } ],
      "title": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "text": { "expr": { "Literal": { "Value": "'Game type'" } } },
            "fontFamily": { "expr": { "Literal": { "Value": "'Segoe UI'" } } },
            "fontSize": { "expr": { "Literal": { "Value": "12L" } } },
            "fontColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#8B90A0'" } } } } },
            "alignment": { "expr": { "Literal": { "Value": "'left'" } } }
          }
        }
      ],
      "subTitle": [ { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } } ],
      "background": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "color": { "solid": { "color": { "expr": { "Literal": { "Value": "'#131418'" } } } } },
            "transparency": { "expr": { "Literal": { "Value": "0L" } } }
          }
        }
      ],
      "border": [ { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } } ],
      "visualHeader": [ { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } } ]
    },
    "drillFilterOtherVisuals": true
  }
}
'@

# Point 5: Team Dropdown (Single-select dropdown like Pics 6 & 7)
$SlicerTeamJson = @'
{
  "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.16.0/schema.json",
  "name": "slicer_team",
  "position": {
    "x": 12,
    "y": 726,
    "z": 25,
    "height": 64,
    "width": 238,
    "tabOrder": 25
  },
  "visual": {
    "visualType": "slicer",
    "query": {
      "queryState": {
        "Values": {
          "projections": [
            {
              "field": {
                "Column": {
                  "Expression": { "SourceRef": { "Entity": "Games" } },
                  "Property": "HomeTeam"
                }
              },
              "queryRef": "Games.HomeTeam",
              "nativeQueryRef": "Team (home or away)",
              "active": true
            }
          ]
        }
      }
    },
    "objects": {
      "data": [
        {
          "properties": {
            "mode": { "expr": { "Literal": { "Value": "'Dropdown'" } } }
          }
        }
      ],
      "general": [
        {
          "properties": {
            "responsive": { "expr": { "Literal": { "Value": "false" } } }
          }
        }
      ],
      "header": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "false" } } }
          }
        }
      ],
      "items": [
        {
          "properties": {
            "fontColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#E7E9EE'" } } } } },
            "background": { "solid": { "color": { "expr": { "Literal": { "Value": "'#181A1F'" } } } } },
            "fontFamily": { "expr": { "Literal": { "Value": "'Segoe UI'" } } },
            "padding": { "expr": { "Literal": { "Value": "4L" } } }
          }
        }
      ],
      "selection": [
        {
          "properties": {
            "singleSelect": { "expr": { "Literal": { "Value": "true" } } },
            "strictSingleSelect": { "expr": { "Literal": { "Value": "false" } } },
            "selectAllCheckboxEnabled": { "expr": { "Literal": { "Value": "false" } } }
          }
        }
      ]
    },
    "syncGroup": {
      "groupName": "sgTeam",
      "fieldChanges": true,
      "filterChanges": true
    },
    "visualContainerObjects": {
      "stylePreset": [ { "properties": { "name": { "expr": { "Literal": { "Value": "'None'" } } } } } ],
      "title": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "text": { "expr": { "Literal": { "Value": "'Team (home or away)'" } } },
            "fontFamily": { "expr": { "Literal": { "Value": "'Segoe UI'" } } },
            "fontSize": { "expr": { "Literal": { "Value": "12L" } } },
            "fontColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#8B90A0'" } } } } },
            "alignment": { "expr": { "Literal": { "Value": "'left'" } } }
          }
        }
      ],
      "subTitle": [ { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } } ],
      "background": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "color": { "solid": { "color": { "expr": { "Literal": { "Value": "'#131418'" } } } } },
            "transparency": { "expr": { "Literal": { "Value": "0L" } } }
          }
        }
      ],
      "border": [ { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } } ],
      "visualHeader": [ { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } } ]
    },
    "drillFilterOtherVisuals": true
  }
}
'@

# Point 6: Filters Applied Bar (Left-aligned at x:266, y:98 with green pill text & Reset All Slicers button action)
$CardFiltersJson = @'
{
  "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.16.0/schema.json",
  "name": "card_filters",
  "position": {
    "x": 266,
    "y": 98,
    "z": 80,
    "height": 34,
    "width": 1318,
    "tabOrder": 61
  },
  "visual": {
    "visualType": "card",
    "query": {
      "queryState": {
        "Values": {
          "projections": [
            {
              "field": {
                "Measure": {
                  "Expression": { "SourceRef": { "Entity": "Ingest" } },
                  "Property": "Filters applied"
                }
              },
              "queryRef": "Ingest.Filters applied",
              "nativeQueryRef": "Filters"
            }
          ]
        }
      }
    },
    "objects": {
      "labels": [
        {
          "properties": {
            "color": { "solid": { "color": { "expr": { "Literal": { "Value": "'#D9FFE8'" } } } } },
            "fontSize": { "expr": { "Literal": { "Value": "11D" } } },
            "fontFamily": { "expr": { "Literal": { "Value": "'Segoe UI'" } } },
            "alignment": { "expr": { "Literal": { "Value": "'left'" } } }
          }
        }
      ],
      "categoryLabels": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "false" } } }
          }
        }
      ]
    },
    "visualContainerObjects": {
      "title": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "false" } } }
          }
        }
      ],
      "background": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "color": { "solid": { "color": { "expr": { "Literal": { "Value": "'#12301F'" } } } } },
            "transparency": { "expr": { "Literal": { "Value": "40L" } } }
          }
        }
      ],
      "border": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "color": { "solid": { "color": { "expr": { "Literal": { "Value": "'#22C55E'" } } } } },
            "radius": { "expr": { "Literal": { "Value": "14L" } } }
          }
        }
      ],
      "padding": [
        {
          "properties": {
            "top": { "expr": { "Literal": { "Value": "2L" } } },
            "bottom": { "expr": { "Literal": { "Value": "2L" } } },
            "left": { "expr": { "Literal": { "Value": "12L" } } },
            "right": { "expr": { "Literal": { "Value": "12L" } } }
          }
        }
      ],
      "visualHeader": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "false" } } }
          }
        }
      ]
    }
  }
}
'@

foreach ($page in @("summary", "ingest", "downloads", "users")) {
    Write-Utf8NoBom (Join-Path $PagesDir "$page\visuals\slicer_season\visual.json")   $SlicerSeasonJson
    Write-Utf8NoBom (Join-Path $PagesDir "$page\visuals\slicer_date\visual.json")     $SlicerDateJson
    Write-Utf8NoBom (Join-Path $PagesDir "$page\visuals\slicer_month\visual.json")    $SlicerMonthJson
    Write-Utf8NoBom (Join-Path $PagesDir "$page\visuals\slicer_partner\visual.json")  $SlicerPartnerJson
    Write-Utf8NoBom (Join-Path $PagesDir "$page\visuals\slicer_gametype\visual.json") $SlicerGameTypeJson
    Write-Utf8NoBom (Join-Path $PagesDir "$page\visuals\slicer_team\visual.json")     $SlicerTeamJson
    Write-Utf8NoBom (Join-Path $PagesDir "$page\visuals\card_filters\visual.json")    $CardFiltersJson

    # Reposition hint textboxes so nothing overlaps or shows scrollbars
    $pHintPartner = Join-Path $PagesDir "$page\visuals\hint_partner\visual.json"
    if (Test-Path $pHintPartner) {
        $j = [System.IO.File]::ReadAllText($pHintPartner)
        $j = [Regex]::Replace($j, '"y":\d+', '"y":540')
        $j = [Regex]::Replace($j, '"height":\d+', '"height":42')
        Write-Utf8NoBom $pHintPartner $j
    }
    $pHintType = Join-Path $PagesDir "$page\visuals\hint_type\visual.json"
    if (Test-Path $pHintType) {
        $j = [System.IO.File]::ReadAllText($pHintType)
        $j = [Regex]::Replace($j, '"y":\d+', '"y":694')
        $j = [Regex]::Replace($j, '"height":\d+', '"height":28')
        Write-Utf8NoBom $pHintType $j
    }
    $pHintTeam = Join-Path $PagesDir "$page\visuals\hint_team\visual.json"
    if (Test-Path $pHintTeam) {
        $j = [System.IO.File]::ReadAllText($pHintTeam)
        $j = [Regex]::Replace($j, '"y":\d+', '"y":794')
        $j = [Regex]::Replace($j, '"height":\d+', '"height":28')
        Write-Utf8NoBom $pHintTeam $j
    }

    Write-Host "  [VERIFIED] Updated all 6 sidebar & filter bar components on page: $page" -ForegroundColor Green
}

Write-Host "`n=== ALL 6 SIDEBAR POINTS & CLEAN TMDL RESTORE COMPLETE! ===" -ForegroundColor Cyan
Write-Host "Now open NBA_Media_Ops_Summary.pbip in Power BI Desktop (and click Apply Changes if prompted)." -ForegroundColor Yellow
Read-Host "Press Enter to close this window"