
param(
    [string]$TemplatePath = (
        Join-Path $PSScriptRoot "..\SpecsViewer.xlsx"
    ),
    [string]$OutputPath = (
        Join-Path $PSScriptRoot "..\outputs\template-analysis.json"
    )
)

$ErrorActionPreference = "Stop"

$excel = $null
$workbook = $null

try {
    if (-not (Test-Path $TemplatePath)) {
        throw "ISMS template not found: $TemplatePath"
    }

    $TemplatePath = (Resolve-Path $TemplatePath).Path

    Write-Host "Starting ISMS-Sentinel template inspection..."

    $excel = New-Object -ComObject Excel.Application
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.EnableEvents = $false
    $excel.AutomationSecurity = 3

    # Open template in read-only mode.
    # Do not update external workbook links.
    $workbook = $excel.Workbooks.Open(
        $TemplatePath, 0, $true
    )

    $report = [ordered]@{
        Workbook = $workbook.Name
        AnalyzedAt = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
        WorksheetCount = $workbook.Worksheets.Count
        Worksheets = @()
    }

    foreach ($sheet in $workbook.Worksheets) {
        Write-Host "Analyzing worksheet: $($sheet.Name)"

        $usedRange = $sheet.UsedRange

        $sheetInfo = [ordered]@{
            Name = $sheet.Name
            Visibility = [int]$sheet.Visible
            Protected = $sheet.ProtectContents
            UsedRange = $usedRange.Address()
            Rows = $usedRange.Rows.Count
            Columns = $usedRange.Columns.Count
            Cells = @()
        }

        foreach ($cell in $usedRange.Cells) {
            try {
                $value = $cell.Value2
                $hasFormula = [bool]$cell.HasFormula

                if (
                    ($null -ne $value -and "$value" -ne "") `
                    -or $hasFormula
                ) {
                    $cellInfo = [ordered]@{
                        Address = $cell.Address(
                            $false, $false
                        )
                        Value = $value
                        DisplayText = $cell.Text
                        HasFormula = $hasFormula
                        Formula = $null
                        NumberFormat = $cell.NumberFormat
                        IsMerged = [bool]$cell.MergeCells
                        MergeRange = $null
                        Locked = $cell.Locked
                    }

                    if ($hasFormula) {
                        $cellInfo.Formula = $cell.Formula
                    }

                    if ($cell.MergeCells) {
                        $mergeArea = $cell.MergeArea
                        $cellInfo.MergeRange = $mergeArea.Address()

                        [void][Runtime.InteropServices.Marshal]::ReleaseComObject(
                            $mergeArea
                        )
                    }

                    $sheetInfo.Cells += $cellInfo
                }
            }
            finally {
                [void][Runtime.InteropServices.Marshal]::ReleaseComObject(
                    $cell
                )
            }
        }

        $report.Worksheets += $sheetInfo

        [void][Runtime.InteropServices.Marshal]::ReleaseComObject(
            $usedRange
        )

        [void][Runtime.InteropServices.Marshal]::ReleaseComObject(
            $sheet
        )
    }

    $outputDirectory = Split-Path -Parent $OutputPath

    if ($outputDirectory -and
        -not (Test-Path $outputDirectory)) {
        New-Item `
            -ItemType Directory `
            -Path $outputDirectory `
            -Force | Out-Null
    }

    $report |
        ConvertTo-Json -Depth 15 |
        Set-Content -Path $OutputPath -Encoding UTF8

    Write-Host ""
    Write-Host "Template inspection completed."
    Write-Host "Worksheets: $($report.WorksheetCount)"
    Write-Host "Output: $OutputPath"
    Write-Host "Original template was not modified."
}
catch {
    Write-Error "ISMS-Sentinel inspection failed: $_"
    exit 1
}
finally {
    if ($null -ne $workbook) {
        $workbook.Close($false)

        [void][Runtime.InteropServices.Marshal]::ReleaseComObject(
            $workbook
        )
    }

    if ($null -ne $excel) {
        $excel.Quit()

        [void][Runtime.InteropServices.Marshal]::ReleaseComObject(
            $excel
        )
    }

    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
