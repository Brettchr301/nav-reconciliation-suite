#Requires -Version 5.1
#Requires -Modules ImportExcel

<#
.SYNOPSIS
    Builds the reconciliation Excel report with multiple tabs.
#>

function New-RecWorkbook {
    param(
        [Parameter(Mandatory)]
        [string]$OutputPath,
        [string]$RecDate,
        [string]$FundName = 'Fund',
        [array]$PositionRec,
        [array]$CashRec,
        [hashtable]$NAVSummary,
        [array]$BreakSummary,
        [hashtable]$Config
    )

    $dateStr = if ($RecDate) { $RecDate } else { Get-Date -Format 'yyyy-MM-dd' }
    $fileName = "${FundName}_NAVRec_${dateStr}.xlsx"
    $fullPath = Join-Path $OutputPath $fileName

    # delete if exists - ImportExcel appends to existing workbooks which causes issues
    if (Test-Path $fullPath) { Remove-Item $fullPath -Force }

    $outputConfig = $Config.Output

    # NAV Summary tab first
    if ($NAVSummary) {
        Add-NAVSummary -FilePath $fullPath -NAVSummary $NAVSummary -Config $outputConfig
    }

    # Position rec
    if ($PositionRec -and $PositionRec.Count -gt 0) {
        Add-PositionRec -FilePath $fullPath -RecData $PositionRec -Config $outputConfig
    }

    # Cash rec
    if ($CashRec -and $CashRec.Count -gt 0) {
        Add-CashRec -FilePath $fullPath -RecData $CashRec -Config $outputConfig
    }

    # Break summary
    if ($BreakSummary -and $BreakSummary.Count -gt 0) {
        Add-BreakSummary -FilePath $fullPath -Breaks $BreakSummary -Config $outputConfig
    }

    Write-Host "Rec workbook saved to: $fullPath" -ForegroundColor Green
    return $fullPath
}

function Add-PositionRec {
    param(
        [string]$FilePath,
        [array]$RecData,
        [hashtable]$Config
    )

    $sheetName = 'Position Rec'

    # Sort: breaks first, then by security
    $sorted = $RecData | Sort-Object -Property @{Expression={$_.HasBreak}; Descending=$true}, SecurityId

    $excelParams = @{
        Path          = $FilePath
        WorksheetName = $sheetName
        AutoSize      = $true
        FreezeTopRow  = $Config.FreezePanes
        AutoFilter    = $Config.AutoFilter
        BoldTopRow    = $true
        PassThru      = $true
    }

    $excel = $sorted | Select-Object SecurityId, Description, Currency,
        @{N='Admin Shares';E={$_.AdminShares}},
        @{N='Custodian Shares';E={$_.CustodianShares}},
        @{N='Internal Shares';E={$_.InternalShares}},
        @{N='Share Diff (A-C)';E={$_.ShareDiffAC}},
        @{N='Admin MV';E={$_.AdminMV}},
        @{N='Custodian MV';E={$_.CustodianMV}},
        @{N='Internal MV';E={$_.InternalMV}},
        @{N='MV Diff (A-C)';E={$_.MVDiffAC}},
        @{N='Admin Cost';E={$_.AdminCost}},
        @{N='Custodian Cost';E={$_.CustodianCost}},
        @{N='Cost Diff';E={$_.CostDiff}},
        @{N='Unreal P&L Diff';E={$_.PnLDiff}},
        @{N='Break';E={if($_.HasBreak){'YES'}else{''}}} |
        Export-Excel @excelParams

    $ws = $excel.Workbook.Worksheets[$sheetName]
    $lastRow = $ws.Dimension.End.Row
    $lastCol = $ws.Dimension.End.Column

    # highlight break rows
    if ($lastRow -gt 1) {
        # find the Break column (last one)
        $breakCol = $lastCol

        for ($r = 2; $r -le $lastRow; $r++) {
            $cellVal = $ws.Cells[$r, $breakCol].Value
            if ($cellVal -eq 'YES') {
                # highlight entire row
                for ($c = 1; $c -le $lastCol; $c++) {
                    $ws.Cells[$r, $c].Style.Font.Color.SetColor([System.Drawing.Color]::Red)
                    $ws.Cells[$r, $c].Style.Font.Bold = $true
                }
            }
        }

        # number formatting for money columns
        $mvFormat = $Config.NumberFormat_MV
        $sharesFormat = $Config.NumberFormat_Shares
        foreach ($col in @(4,5,6,7)) {  # share columns
            Set-ExcelRange -Worksheet $ws -Range "$((Get-ExcelColumnName $col))2:$((Get-ExcelColumnName $col))$lastRow" -NumberFormat $sharesFormat
        }
        foreach ($col in @(8,9,10,11,12,13,14,15)) {  # MV and cost columns
            Set-ExcelRange -Worksheet $ws -Range "$((Get-ExcelColumnName $col))2:$((Get-ExcelColumnName $col))$lastRow" -NumberFormat $mvFormat
        }
    }

    Format-RecSheet -Worksheet $ws -Config $Config
    Close-ExcelPackage $excel
}

function Add-CashRec {
    param(
        [string]$FilePath,
        [array]$RecData,
        [hashtable]$Config
    )

    $sheetName = 'Cash Rec'

    $excelParams = @{
        Path          = $FilePath
        WorksheetName = $sheetName
        AutoSize      = $true
        FreezeTopRow  = $Config.FreezePanes
        AutoFilter    = $Config.AutoFilter
        BoldTopRow    = $true
        PassThru      = $true
    }

    $excel = $RecData | Select-Object Currency,
        @{N='Admin Settled';E={$_.AdminSettled}},
        @{N='Custodian Settled';E={$_.CustodianSettled}},
        @{N='Settled Diff';E={$_.SettledDiff}},
        @{N='Admin Pending';E={$_.AdminPending}},
        @{N='Custodian Pending';E={$_.CustodianPending}},
        @{N='Pending Diff';E={$_.PendingDiff}},
        @{N='Admin Total';E={$_.AdminTotal}},
        @{N='Custodian Total';E={$_.CustodianTotal}},
        @{N='Total Diff';E={$_.TotalDiff}},
        @{N='FX Rate Admin';E={$_.FXRateAdmin}},
        @{N='FX Rate Custodian';E={$_.FXRateCustodian}},
        @{N='FX Diff';E={$_.FXDiff}},
        @{N='Break';E={if($_.HasBreak){'YES'}else{''}}} |
        Export-Excel @excelParams

    $ws = $excel.Workbook.Worksheets[$sheetName]
    $lastRow = $ws.Dimension.End.Row
    $lastCol = $ws.Dimension.End.Column

    # highlight breaks
    if ($lastRow -gt 1) {
        for ($r = 2; $r -le $lastRow; $r++) {
            $cellVal = $ws.Cells[$r, $lastCol].Value
            if ($cellVal -eq 'YES') {
                for ($c = 1; $c -le $lastCol; $c++) {
                    $ws.Cells[$r, $c].Style.Font.Color.SetColor([System.Drawing.Color]::Red)
                    $ws.Cells[$r, $c].Style.Font.Bold = $true
                }
            }
        }
    }

    Format-RecSheet -Worksheet $ws -Config $Config
    Close-ExcelPackage $excel
}

function Add-NAVSummary {
    param(
        [string]$FilePath,
        [hashtable]$NAVSummary,
        [hashtable]$Config
    )

    $sheetName = 'NAV Summary'

    # build summary rows
    $summaryData = @(
        [PSCustomObject]@{ Item='Total Long Positions';  Admin=$NAVSummary.AdminTotalLong;  Custodian=$NAVSummary.CustodianTotalLong;  Internal=$NAVSummary.InternalTotalLong;  Difference=$NAVSummary.DiffTotalLong }
        [PSCustomObject]@{ Item='Total Short Positions'; Admin=$NAVSummary.AdminTotalShort; Custodian=$NAVSummary.CustodianTotalShort; Internal=$NAVSummary.InternalTotalShort; Difference=$NAVSummary.DiffTotalShort }
        [PSCustomObject]@{ Item='Total Cash';            Admin=$NAVSummary.AdminTotalCash;  Custodian=$NAVSummary.CustodianTotalCash;  Internal=$NAVSummary.InternalTotalCash;  Difference=$NAVSummary.DiffTotalCash }
        [PSCustomObject]@{ Item='Accrued Income';        Admin=$NAVSummary.AdminAccruals;   Custodian=$NAVSummary.CustodianAccruals;   Internal=$NAVSummary.InternalAccruals;   Difference=$NAVSummary.DiffAccruals }
        [PSCustomObject]@{ Item='Other Assets';          Admin=$NAVSummary.AdminOtherAssets; Custodian=$NAVSummary.CustodianOtherAssets; Internal=$NAVSummary.InternalOtherAssets; Difference=$NAVSummary.DiffOtherAssets }
        [PSCustomObject]@{ Item='Total Assets';          Admin=$NAVSummary.AdminTotalAssets; Custodian=$NAVSummary.CustodianTotalAssets; Internal=$NAVSummary.InternalTotalAssets; Difference=$NAVSummary.DiffTotalAssets }
        [PSCustomObject]@{ Item='Total Liabilities';     Admin=$NAVSummary.AdminTotalLiab;  Custodian=$NAVSummary.CustodianTotalLiab;  Internal=$NAVSummary.InternalTotalLiab;  Difference=$NAVSummary.DiffTotalLiab }
        [PSCustomObject]@{ Item='Net Assets';            Admin=$NAVSummary.AdminNetAssets;  Custodian=$NAVSummary.CustodianNetAssets;  Internal=$NAVSummary.InternalNetAssets;  Difference=$NAVSummary.DiffNetAssets }
        [PSCustomObject]@{ Item='Shares Outstanding';    Admin=$NAVSummary.AdminShares;     Custodian=$NAVSummary.CustodianShares;     Internal=$NAVSummary.InternalShares;     Difference=$NAVSummary.DiffShares }
        [PSCustomObject]@{ Item='NAV Per Share';         Admin=$NAVSummary.AdminNAVPerShare; Custodian=$NAVSummary.CustodianNAVPerShare; Internal=$NAVSummary.InternalNAVPerShare; Difference=$NAVSummary.DiffNAVPerShare }
    )

    $excelParams = @{
        Path          = $FilePath
        WorksheetName = $sheetName
        AutoSize      = $true
        BoldTopRow    = $true
        PassThru      = $true
        MoveToStart   = $true
    }

    $excel = $summaryData | Export-Excel @excelParams

    $ws = $excel.Workbook.Worksheets[$sheetName]
    $lastRow = $ws.Dimension.End.Row

    # highlight any non-zero differences
    for ($r = 2; $r -le $lastRow; $r++) {
        $diffVal = $ws.Cells[$r, 5].Value
        if ($diffVal -ne $null -and $diffVal -ne 0) {
            for ($c = 1; $c -le 5; $c++) {
                $ws.Cells[$r, $c].Style.Font.Color.SetColor([System.Drawing.Color]::Red)
            }
        }
    }

    # format columns B-E as currency
    $mvFmt = $Config.NumberFormat_MV
    for ($col = 2; $col -le 5; $col++) {
        Set-ExcelRange -Worksheet $ws -Range "$((Get-ExcelColumnName $col))2:$((Get-ExcelColumnName $col))$lastRow" -NumberFormat $mvFmt
    }

    Format-RecSheet -Worksheet $ws -Config $Config
    Close-ExcelPackage $excel
}

function Add-BreakSummary {
    param(
        [string]$FilePath,
        [array]$Breaks,
        [hashtable]$Config
    )

    $sheetName = 'Break Summary'

    $excelParams = @{
        Path          = $FilePath
        WorksheetName = $sheetName
        AutoSize      = $true
        FreezeTopRow  = $Config.FreezePanes
        AutoFilter    = $Config.AutoFilter
        BoldTopRow    = $true
        PassThru      = $true
    }

    $excel = $Breaks | Select-Object SecurityId, Description, BreakType, Amount,
        @{N='Age (Days)';E={$_.AgeDays}},
        Status,
        @{N='First Seen';E={$_.FirstSeen}},
        @{N='Last Seen';E={$_.LastSeen}},
        Comment |
        Export-Excel @excelParams

    $ws = $excel.Workbook.Worksheets[$sheetName]
    $lastRow = $ws.Dimension.End.Row
    $lastCol = $ws.Dimension.End.Column

    # color code by status
    if ($lastRow -gt 1) {
        $statusCol = 6  # Status column

        for ($r = 2; $r -le $lastRow; $r++) {
            $status = $ws.Cells[$r, $statusCol].Value
            $color = switch ($status) {
                'New'      { [System.Drawing.Color]::Red }
                'Aged'     { [System.Drawing.Color]::DarkOrange }
                'Stale'    { [System.Drawing.Color]::DarkRed }
                'Resolved' { [System.Drawing.Color]::Green }
                default    { $null }
            }
            if ($color) {
                for ($c = 1; $c -le $lastCol; $c++) {
                    $ws.Cells[$r, $c].Style.Font.Color.SetColor($color)
                }
            }
        }
    }

    Format-RecSheet -Worksheet $ws -Config $Config
    Close-ExcelPackage $excel
}

function Format-RecSheet {
    param(
        [object]$Worksheet,
        [hashtable]$Config
    )

    # header styling
    if ($Worksheet.Dimension) {
        $lastCol = $Worksheet.Dimension.End.Column
        for ($c = 1; $c -le $lastCol; $c++) {
            $Worksheet.Cells[1, $c].Style.Font.Bold = $true
            $Worksheet.Cells[1, $c].Style.Font.Size = 11
        }

        # auto-fit columns (ImportExcel AutoSize handles most of this but
        # sometimes it's too tight)
        $Worksheet.Cells[$Worksheet.Dimension.Address].AutoFitColumns()
    }
}

# helper - convert column number to Excel letter
function Get-ExcelColumnName {
    param([int]$ColumnNumber)

    $name = ''
    while ($ColumnNumber -gt 0) {
        $mod = ($ColumnNumber - 1) % 26
        $name = [char](65 + $mod) + $name
        $ColumnNumber = [math]::Floor(($ColumnNumber - 1) / 26)
    }
    return $name
}
