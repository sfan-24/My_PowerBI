# update_sidebar.ps1
# Rebuilds the Left Filter Sidebar across all 4 pages (Summary, Ingest, Downloads, Users)
# to match the HTML Demo (Pic 2) and wires dynamic DAX filtering for both sample & production data.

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

Write-Host "Updating Sidebar UI & Dynamic Wiring in: $Root" -ForegroundColor Cyan

# ==============================================================================
# 1. ADD DYNAMIC MONTH FILTER MEASURE IN Ingest.tmdl
#    (Ensures Month slicer only shows months that actually have data & respects Season slicer)
# ==============================================================================
$IngestTmdlPath = Join-Path $ModelDir "definition\tables\Ingest.tmdl"
if (Test-Path $IngestTmdlPath) {
    $ing = [System.IO.File]::ReadAllText($IngestTmdlPath)
    if ($ing -notmatch "measure 'Sidebar month active'") {
        $measureBlock = @'

    measure 'Sidebar month active' = ```
                VAR season =
                    SELECTEDVALUE ( SeasonPick[Season], "All" )
                VAR seasonAll =
                    season = "All" || ISBLANK ( season )
                VAR nIng =
                    IF (
                        seasonAll,
                        CALCULATE ( COUNTROWS ( Ingest ), REMOVEFILTERS ( Ingest[GameType] ), REMOVEFILTERS ( Games ) ),
                        CALCULATE ( COUNTROWS ( Ingest ), Dates[Season] = season, REMOVEFILTERS ( Ingest[GameType] ), REMOVEFILTERS ( Games ) )
                    )
                RETURN
                    IF ( NOT ISBLANK ( nIng ) && nIng > 0, 1, 0 )
            ```
        formatString: 0
        isHidden
        lineageTag: c4e8a1b2-3333-4ccc-8ddd-000000000199

'@
        # Insert right before the first column definition in Ingest.tmdl
        $ing = $ing.Replace("`tcolumn GameNo", $measureBlock + "`tcolumn GameNo")
        Write-Utf8NoBom $IngestTmdlPath $ing
        Write-Host "  [OK] Added dynamic 'Sidebar month active' measure to Ingest.tmdl" -ForegroundColor Green
    }
}

# ==============================================================================
# 2. DEFINE EXACT DEMO SIDEBAR VISUAL JSONS (MATCHING PIC 2)
# ==============================================================================

$SideJson = @'
{
  "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.16.0/schema.json",
  "name": "side",
  "position": {
    "x": 0,
    "y": 52,
    "z": 1,
    "height": 1972,
    "width": 254,
    "tabOrder": 1
  },
  "visual": {
    "visualType": "shape",
    "objects": {
      "shape": [
        {
          "properties": {
            "tileShape": { "expr": { "Literal": { "Value": "'rectangle'" } } }
          }
        }
      ],
      "fill": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "false" } } },
            "fillColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#131418'" } } } } },
            "transparency": { "expr": { "Literal": { "Value": "100D" } } }
          }
        }
      ],
      "outline": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "false" } } },
            "lineColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#2A2D35'" } } } } },
            "weight": { "expr": { "Literal": { "Value": "0D" } } }
          }
        }
      ]
    },
    "visualContainerObjects": {
      "title": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "false" } } },
            "text": { "expr": { "Literal": { "Value": "' '" } } }
          }
        }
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
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "color": { "solid": { "color": { "expr": { "Literal": { "Value": "'#2A2D35'" } } } } },
            "width": { "expr": { "Literal": { "Value": "1L" } } }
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

$TxtFiltersJson = @'
{
  "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.16.0/schema.json",
  "name": "txt_filters",
  "position": {
    "x": 12,
    "y": 62,
    "z": 10,
    "height": 28,
    "width": 230,
    "tabOrder": 10
  },
  "visual": {
    "visualType": "textbox",
    "objects": {
      "general": [
        {
          "properties": {
            "paragraphs": [
              {
                "textRuns": [
                  {
                    "value": "FILTERS",
                    "textStyle": {
                      "fontFamily": "Segoe UI",
                      "fontSize": "11px",
                      "fontWeight": "bold",
                      "color": "#8B90A0"
                    }
                  }
                ]
              }
            ]
          }
        }
      ]
    },
    "visualContainerObjects": {
      "stylePreset": [
        { "properties": { "name": { "expr": { "Literal": { "Value": "'None'" } } } } }
      ],
      "title": [
        { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } }
      ],
      "background": [
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "false" } } }
          }
        }
      ],
      "border": [
        { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } }
      ],
      "visualHeader": [
        { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } }
      ]
    }
  }
}
'@

$SlicerSeasonJson = @'
{
  "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.7.0/schema.json",
  "name": "slicer_season",
  "position": {
    "x": 12,
    "y": 92,
    "z": 20,
    "height": 62,
    "width": 230,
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
            "autoGrid": { "expr": { "Literal": { "Value": "false" } } },
            "maxTiles": { "expr": { "Literal": { "Value": "6L" } } },
            "columnCount": { "expr": { "Literal": { "Value": "3L" } } },
            "rowCount": { "expr": { "Literal": { "Value": "1L" } } },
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
            "horizontalAlignment": { "expr": { "Literal": { "Value": "'center'" } } }
          },
          "selector": { "id": "default" }
        },
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "fontColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#D9FFE8'" } } } } },
            "fontSize": { "expr": { "Literal": { "Value": "11L" } } },
            "fontFamily": { "expr": { "Literal": { "Value": "'Segoe UI'" } } },
            "horizontalAlignment": { "expr": { "Literal": { "Value": "'center'" } } }
          },
          "selector": { "id": "selected" }
        }
      ],
      "padding": [
        {
          "properties": {
            "paddingSelection": { "expr": { "Literal": { "Value": "'Custom'" } } },
            "topMargin": { "expr": { "Literal": { "Value": "4L" } } },
            "bottomMargin": { "expr": { "Literal": { "Value": "4L" } } },
            "leftMargin": { "expr": { "Literal": { "Value": "4L" } } },
            "rightMargin": { "expr": { "Literal": { "Value": "4L" } } }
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
      "groupName": "sgSeason",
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
            "text": { "expr": { "Literal": { "Value": "'Season'" } } },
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

$SlicerDateJson = @'
{
  "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.16.0/schema.json",
  "name": "slicer_date",
  "position": {
    "x": 12,
    "y": 166,
    "z": 21,
    "height": 60,
    "width": 230,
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
            "outlineColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#2A2D35'" } } } } },
            "fontFamily": { "expr": { "Literal": { "Value": "'Segoe UI'" } } },
            "textSize": { "expr": { "Literal": { "Value": "11D" } } },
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
      "groupName": "sgDate",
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
            "text": { "expr": { "Literal": { "Value": "'Date range (business day, ET)'" } } },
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

$SlicerMonthJson = @'
{
  "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.16.0/schema.json",
  "name": "slicer_month",
  "position": {
    "x": 12,
    "y": 238,
    "z": 22,
    "height": 156,
    "width": 230,
    "tabOrder": 22
  },
  "filterConfig": {
    "filters": [
      {
        "name": "activeMonthsOnly",
        "field": {
          "Measure": {
            "Expression": { "SourceRef": { "Entity": "Ingest" } },
            "Property": "Sidebar month active"
          }
        },
        "type": "Advanced",
        "filter": {
          "Version": 2,
          "From": [ { "Name": "i", "Entity": "Ingest", "Type": 0 } ],
          "Where": [
            {
              "Condition": {
                "Comparison": {
                  "ComparisonKind": 1,
                  "Left": {
                    "Measure": {
                      "Expression": { "SourceRef": { "Source": "i" } },
                      "Property": "Sidebar month active"
                    }
                  },
                  "Right": { "Literal": { "Value": "0L" } }
                }
              }
            }
          ]
        }
      }
    ]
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
            "columnPadding": { "expr": { "Literal": { "Value": "5L" } } },
            "rowPadding": { "expr": { "Literal": { "Value": "5L" } } },
            "showFixedSize": { "expr": { "Literal": { "Value": "true" } } },
            "fixedWidth": { "expr": { "Literal": { "Value": "71L" } } },
            "fixedHeight": { "expr": { "Literal": { "Value": "28L" } } },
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

$SlicerPartnerJson = @'
{
  "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.16.0/schema.json",
  "name": "slicer_partner",
  "position": {
    "x": 12,
    "y": 406,
    "z": 23,
    "height": 130,
    "width": 230,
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
            "autoGrid": { "expr": { "Literal": { "Value": "false" } } },
            "maxTiles": { "expr": { "Literal": { "Value": "20L" } } },
            "columnCount": { "expr": { "Literal": { "Value": "2L" } } },
            "rowCount": { "expr": { "Literal": { "Value": "3L" } } },
            "columnPadding": { "expr": { "Literal": { "Value": "5L" } } },
            "rowPadding": { "expr": { "Literal": { "Value": "5L" } } },
            "showFixedSize": { "expr": { "Literal": { "Value": "true" } } },
            "fixedWidth": { "expr": { "Literal": { "Value": "110L" } } },
            "fixedHeight": { "expr": { "Literal": { "Value": "28L" } } },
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
        }
      ],
      "padding": [
        {
          "properties": {
            "paddingSelection": { "expr": { "Literal": { "Value": "'Custom'" } } },
            "topMargin": { "expr": { "Literal": { "Value": "4L" } } },
            "bottomMargin": { "expr": { "Literal": { "Value": "4L" } } },
            "leftMargin": { "expr": { "Literal": { "Value": "10L" } } },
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
            "width": { "expr": { "Literal": { "Value": "6L" } } },
            "color": { "solid": { "color": { "expr": { "Literal": { "Value": "'#3A3F4B'" } } } } }
          },
          "selector": { "id": "default" }
        },
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "position": { "expr": { "Literal": { "Value": "'Left'" } } },
            "width": { "expr": { "Literal": { "Value": "6L" } } },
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
            "width": { "expr": { "Literal": { "Value": "6L" } } },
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
            "width": { "expr": { "Literal": { "Value": "6L" } } },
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
            "width": { "expr": { "Literal": { "Value": "6L" } } },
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
            "width": { "expr": { "Literal": { "Value": "6L" } } },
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
            "width": { "expr": { "Literal": { "Value": "6L" } } },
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
        {
          "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } },
          "selector": { "id": "default" }
        }
      ]
    },
    "syncGroup": {
      "groupName": "sgPartner",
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
            "text": { "expr": { "Literal": { "Value": "'Partner (sends the files)'" } } },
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

$HintPartnerJson = @'
{
  "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.16.0/schema.json",
  "name": "hint_partner",
  "position": {
    "x": 12,
    "y": 538,
    "z": 12,
    "height": 48,
    "width": 230,
    "tabOrder": 12
  },
  "visual": {
    "visualType": "textbox",
    "objects": {
      "general": [
        {
          "properties": {
            "paragraphs": [
              {
                "textRuns": [
                  {
                    "value": "National broadcaster that sent the game's files. Applies to Ingest & Downloads",
                    "textStyle": {
                      "fontFamily": "Segoe UI",
                      "fontSize": "10.5px",
                      "fontWeight": "normal",
                      "color": "#5C6070"
                    }
                  }
                ]
              }
            ]
          }
        }
      ]
    },
    "visualContainerObjects": {
      "stylePreset": [
        { "properties": { "name": { "expr": { "Literal": { "Value": "'None'" } } } } }
      ],
      "title": [
        { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } }
      ],
      "background": [
        { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } }
      ],
      "border": [
        { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } }
      ],
      "visualHeader": [
        { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } }
      ]
    }
  }
}
'@

$SlicerGameTypeJson = @'
{
  "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.16.0/schema.json",
  "name": "slicer_gametype",
  "position": {
    "x": 12,
    "y": 592,
    "z": 24,
    "height": 98,
    "width": 230,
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
            "autoGrid": { "expr": { "Literal": { "Value": "false" } } },
            "maxTiles": { "expr": { "Literal": { "Value": "16L" } } },
            "columnCount": { "expr": { "Literal": { "Value": "2L" } } },
            "rowCount": { "expr": { "Literal": { "Value": "2L" } } },
            "columnPadding": { "expr": { "Literal": { "Value": "5L" } } },
            "rowPadding": { "expr": { "Literal": { "Value": "5L" } } },
            "showFixedSize": { "expr": { "Literal": { "Value": "true" } } },
            "fixedWidth": { "expr": { "Literal": { "Value": "110L" } } },
            "fixedHeight": { "expr": { "Literal": { "Value": "28L" } } },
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
        }
      ],
      "padding": [
        {
          "properties": {
            "paddingSelection": { "expr": { "Literal": { "Value": "'Custom'" } } },
            "topMargin": { "expr": { "Literal": { "Value": "4L" } } },
            "bottomMargin": { "expr": { "Literal": { "Value": "4L" } } },
            "leftMargin": { "expr": { "Literal": { "Value": "10L" } } },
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
            "width": { "expr": { "Literal": { "Value": "6L" } } },
            "color": { "solid": { "color": { "expr": { "Literal": { "Value": "'#3A3F4B'" } } } } }
          },
          "selector": { "id": "default" }
        },
        {
          "properties": {
            "show": { "expr": { "Literal": { "Value": "true" } } },
            "position": { "expr": { "Literal": { "Value": "'Left'" } } },
            "width": { "expr": { "Literal": { "Value": "6L" } } },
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
            "width": { "expr": { "Literal": { "Value": "6L" } } },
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
            "width": { "expr": { "Literal": { "Value": "6L" } } },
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
            "width": { "expr": { "Literal": { "Value": "6L" } } },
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
        {
          "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } },
          "selector": { "id": "default" }
        }
      ]
    },
    "syncGroup": {
      "groupName": "sgGameType",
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
            "text": { "expr": { "Literal": { "Value": "'Game type'" } } },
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

$HintTypeJson = @'
{
  "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.16.0/schema.json",
  "name": "hint_type",
  "position": {
    "x": 12,
    "y": 692,
    "z": 12,
    "height": 32,
    "width": 230,
    "tabOrder": 12
  },
  "visual": {
    "visualType": "textbox",
    "objects": {
      "general": [
        {
          "properties": {
            "paragraphs": [
              {
                "textRuns": [
                  {
                    "value": "Applies to Ingest & Downloads",
                    "textStyle": {
                      "fontFamily": "Segoe UI",
                      "fontSize": "10.5px",
                      "fontWeight": "normal",
                      "color": "#5C6070"
                    }
                  }
                ]
              }
            ]
          }
        }
      ]
    },
    "visualContainerObjects": {
      "stylePreset": [
        { "properties": { "name": { "expr": { "Literal": { "Value": "'None'" } } } } }
      ],
      "title": [
        { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } }
      ],
      "background": [
        { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } }
      ],
      "border": [
        { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } }
      ],
      "visualHeader": [
        { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } }
      ]
    }
  }
}
'@

$SlicerTeamJson = @'
{
  "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.16.0/schema.json",
  "name": "slicer_team",
  "position": {
    "x": 12,
    "y": 728,
    "z": 25,
    "height": 58,
    "width": 230,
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
            "outlineColor": { "solid": { "color": { "expr": { "Literal": { "Value": "'#2A2D35'" } } } } },
            "fontFamily": { "expr": { "Literal": { "Value": "'Segoe UI'" } } },
            "textSize": { "expr": { "Literal": { "Value": "11D" } } },
            "padding": { "expr": { "Literal": { "Value": "4L" } } }
          }
        }
      ],
      "selection": [
        {
          "properties": {
            "singleSelect": { "expr": { "Literal": { "Value": "true" } } },
            "strictSingleSelect": { "expr": { "Literal": { "Value": "false" } } },
            "selectAllCheckboxEnabled": { "expr": { "Literal": { "Value": "true" } } }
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
      "stylePreset": [
        { "properties": { "name": { "expr": { "Literal": { "Value": "'None'" } } } } }
      ],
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

$HintTeamJson = @'
{
  "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.16.0/schema.json",
  "name": "hint_team",
  "position": {
    "x": 12,
    "y": 788,
    "z": 12,
    "height": 32,
    "width": 230,
    "tabOrder": 12
  },
  "visual": {
    "visualType": "textbox",
    "objects": {
      "general": [
        {
          "properties": {
            "paragraphs": [
              {
                "textRuns": [
                  {
                    "value": "Applies to all pages except Users",
                    "textStyle": {
                      "fontFamily": "Segoe UI",
                      "fontSize": "10.5px",
                      "fontWeight": "normal",
                      "color": "#5C6070"
                    }
                  }
                ]
              }
            ]
          }
        }
      ]
    },
    "visualContainerObjects": {
      "stylePreset": [
        { "properties": { "name": { "expr": { "Literal": { "Value": "'None'" } } } } }
      ],
      "title": [
        { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } }
      ],
      "background": [
        { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } }
      ],
      "border": [
        { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } }
      ],
      "visualHeader": [
        { "properties": { "show": { "expr": { "Literal": { "Value": "false" } } } } }
      ]
    }
  }
}
'@

# ==============================================================================
# 3. WRITE UPDATED SIDEBAR VISUALS TO ALL 4 PAGES (summary, ingest, downloads, users)
# ==============================================================================
$SidebarMap = @{
    "side"            = $SideJson
    "txt_filters"     = $TxtFiltersJson
    "slicer_season"   = $SlicerSeasonJson
    "slicer_date"     = $SlicerDateJson
    "slicer_month"    = $SlicerMonthJson
    "slicer_partner"  = $SlicerPartnerJson
    "hint_partner"    = $HintPartnerJson
    "slicer_gametype" = $SlicerGameTypeJson
    "hint_type"       = $HintTypeJson
    "slicer_team"     = $SlicerTeamJson
    "hint_team"       = $HintTeamJson
}

foreach ($page in @("summary", "ingest", "downloads", "users")) {
    foreach ($visName in $SidebarMap.Keys) {
        $visPath = Join-Path $ReportDir "definition\pages\$page\visuals\$visName\visual.json"
        if (Test-Path $visPath) {
            Write-Utf8NoBom $visPath $SidebarMap[$visName]
            Write-Host "  [OK] Updated $page/$visName" -ForegroundColor Green
        }
    }
}

Write-Host "`nSidebar update complete across all 4 pages!" -ForegroundColor Cyan
Read-Host "Press Enter to close this window"