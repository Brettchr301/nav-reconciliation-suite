#Requires -Version 5.1
#Requires -Modules ImportExcel

<#
.SYNOPSIS
    Reconciles NAV between fund administrator, custodian, and internal books.
.DESCRIPTION
    Compares positions, market values, cash balances, accruals, and P&L across
    up to three sources. Outputs an Excel workbook with breaks highlighted.
.PARAMETER AdminFile
    Path to the administrator NAV package file (CSV or XLSX).
.PARAMETER CustodianFile
    Path to the custodian/prime broker statement file.
.PARAMETER InternalFile
    Optional. Path to internal books/GL export for three-way rec.
.PARAMETER OutputPath
    Directory where the rec workbook will be saved.
.PARAMETER Tolerance
    Override default tolerance for all comparison types.
.PARAMETER RecDate
    Reconciliation date (defaults to today). Format: yyyy-MM-dd
.EXAMPLE
    .\Reconcile-NAV.ps1 -AdminFile "C:\nav\admin.csv" -CustodianFile "C:\nav\custodian.xlsx" -OutputPath "C:\recs"
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [ValidateScript({ Test-Path $_ })]
    [string]$AdminFile,

    [Parameter(Mandatory)]
    [ValidateScript({ Test-Path $_ })]
    [string]$CustodianFile,

    [ValidateScript({ Test-Path $_ })]
    [string]$InternalFile,

    [Parameter(Mandatory)]
    [string]$OutputPath,

    [decimal]$Tolerance,

    [string]$RecDate
)

$ErrorActionPreference = 'Stop'
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path

# dot-source dependencies
. "$scriptDir\Import-Formats.ps1"
. "$scriptDir\Build-RecReport.ps1"
. "$scriptDir\Track-Breaks.ps1"

# load config
$Config = Import-PowerShellDataFile -Path "$scriptDir\Config.psd1"

# apply tolerance override if specified
if ($Tolerance) {
    foreach ($key in @($Config.Tolerances.Keys)) {
        $Config.Tolerances[$key] = $Tolerance
    }
    Write-Host "Tolerance override applied: $Tolerance for all comparison types" -ForegroundColor Yellow
}

$recDate = if ($RecDate) { $RecDate } else { Get-Date -Format 'yyyy-MM-dd' }
Write-Host "`n=== NAV Reconciliation - $recDate ===" -ForegroundColor Cyan
Write-Host "Admin file:     $AdminFile"
Write-Host "Custodian file: $CustodianFile"
if ($InternalFile) { Write-Host "Internal file:  $InternalFile" }
Write-Host ""

# ensure output directory exists
if (-not (Test-Path $OutputPath)) {
    New-Item -Path $OutputPath -ItemType Directory -Force | Out-Null
}

# ---- Step 1: Import data ----
Write-Host "Importing data..." -ForegroundColor Cyan

$adminData = Import-AdminNAV -FilePath $AdminFile -Config $Config
Write-Host "  Admin: $($adminData.Positions.Count) positions, $($adminData.Cash.Count) cash entries"

$custData = Import-CustodianStatement -FilePath $CustodianFile -Config $Config
Write-Host "  Custodian: $($custData.Positions.Count) positions, $($custData.Cash.Count) cash entries"

$internalData = $null
if ($InternalFile) {
    $internalData = Import-InternalBooks -FilePath $InternalFile
    Write-Host "  Internal: $($internalData.Positions.Count) positions, $($internalData.Cash.Count) cash entries"
}

# ---- Step 2: Compare ----
Write-Host "`nRunning comparisons..." -ForegroundColor Cyan

$positionRec = Compare-Positions -AdminPositions $adminData.Positions `
                                  -CustodianPositions $custData.Positions `
                                  -InternalPositions $(if($internalData){$internalData.Positions}else{$null}) `
                                  -Tolerance $Config.Tolerances

$cashRec = Compare-CashBalances -AdminCash $adminData.Cash `
                                 -CustodianCash $custData.Cash `
                                 -InternalCash $(if($internalData){$internalData.Cash}else{$null}) `
                                 -Tolerance $Config.Tolerances

$accrualRec = Compare-Accruals -AdminPositions $adminData.Positions `
                                -CustodianPositions $custData.Positions `
                                -Tolerance $Config.Tolerances

# ---- Step 3: Identify breaks ----
$allBreaks = Get-NAVBreaks -PositionRec $positionRec -CashRec $cashRec -AccrualRec $accrualRec

# Build NAV summary
$navSummary = Build-NAVSummary -AdminData $adminData -CustodianData $custData -InternalData $internalData

# ---- Step 4: Age breaks ----
$breakLogPath = Join-Path $OutputPath $Config.BreakTracking.LogFileName
$priorBreaks = Import-PriorBreaks -LogPath $breakLogPath
$agedBreaks = Age-Breaks -CurrentBreaks $allBreaks -PriorBreaks $priorBreaks `
                         -StaleDays $Config.BreakTracking.StaleDays -RecDate $recDate

# ---- Step 5: Output ----
Write-Host "`nBuilding report..." -ForegroundColor Cyan

$fundName = if ($adminData.Positions.Count -gt 0) { $adminData.Positions[0].FundName } else { 'Fund' }
# clean up fund name for filename
$fundName = $fundName -replace '[\\/:*?"<>|]', '_'

$workbookPath = New-RecWorkbook -OutputPath $OutputPath -RecDate $recDate -FundName $fundName `
                                 -PositionRec $positionRec -CashRec $cashRec `
                                 -NAVSummary $navSummary -BreakSummary $agedBreaks -Config $Config

# Save break log
Export-BreakLog -Breaks $agedBreaks -LogPath $breakLogPath -ResolvedRetention $Config.BreakTracking.ResolvedRetention

# ---- Step 6: Summary ----
$posBreaks = ($positionRec | Where-Object { $_.HasBreak }).Count
$cashBreaks = ($cashRec | Where-Object { $_.HasBreak }).Count
$newBreaks = ($agedBreaks | Where-Object { $_.Status -eq 'New' }).Count
$resolvedBreaks = ($agedBreaks | Where-Object { $_.Status -eq 'Resolved' }).Count
$staleBreaks = ($agedBreaks | Where-Object { $_.Status -eq 'Stale' }).Count

Write-Host "`n=== Reconciliation Summary ===" -ForegroundColor Cyan
Write-Host "  Positions compared: $($positionRec.Count)"
Write-Host "  Position breaks:    $posBreaks" -ForegroundColor $(if($posBreaks -gt 0){'Red'}else{'Green'})
Write-Host "  Cash breaks:        $cashBreaks" -ForegroundColor $(if($cashBreaks -gt 0){'Red'}else{'Green'})
Write-Host "  New breaks:         $newBreaks" -ForegroundColor $(if($newBreaks -gt 0){'Yellow'}else{'Green'})
Write-Host "  Resolved:           $resolvedBreaks" -ForegroundColor Green
Write-Host "  Stale (>$($Config.BreakTracking.StaleDays) days):   $staleBreaks" -ForegroundColor $(if($staleBreaks -gt 0){'Red'}else{'Green'})
Write-Host ""

# NAV-level diff
if ($navSummary.DiffNetAssets -ne 0) {
    Write-Host "  *** NAV DIFFERENCE: $($navSummary.DiffNetAssets.ToString('N2')) ***" -ForegroundColor Red
} else {
    Write-Host "  NAV: CLEAN" -ForegroundColor Green
}

Write-Host "`nOutput: $workbookPath" -ForegroundColor Green

# ---- Email alert ----
if ($Config.EmailNotification.Enabled) {
    $materialBreaks = $allBreaks | Where-Object {
        [Math]::Abs($_.Amount) -ge $Config.EmailNotification.MaterialityThreshold
    }
    if ($materialBreaks.Count -gt 0) {
        $body = "NAV Rec for $recDate - $($materialBreaks.Count) material break(s) found.`n"
        $body += "See attached workbook for details.`n`n"
        foreach ($mb in $materialBreaks) {
            $body += "  $($mb.SecurityId) - $($mb.BreakType): $($mb.Amount.ToString('N2'))`n"
        }

        try {
            Send-MailMessage -From $Config.EmailNotification.From `
                             -To $Config.EmailNotification.To `
                             -Subject "$($Config.EmailNotification.Subject) - $recDate" `
                             -Body $body `
                             -SmtpServer $Config.EmailNotification.SmtpServer `
                             -Attachments $workbookPath
            Write-Host "Email alert sent." -ForegroundColor Yellow
        }
        catch {
            Write-Warning "Failed to send email alert: $_"
        }
    }
}


# ========================
# Core functions
# ========================

function Import-AdminNAV {
    param(
        [string]$FilePath,
        [hashtable]$Config
    )

    $format = Detect-FileFormat -FilePath $FilePath -FormatRules $Config.FormatDetection
    if (-not $format) {
        throw "Cannot detect admin file format for: $FilePath"
    }

    Write-Host "  Detected admin format: $format"

    $positions = switch ($format) {
        'SEI'   { Import-SEIFormat -FilePath $FilePath }
        'SSC'   { Import-SSCFormat -FilePath $FilePath }
        'Citco' { Import-CitcoFormat -FilePath $FilePath }
        default { throw "Unsupported admin format: $format" }
    }

    # extract cash entries (these are positions with certain asset classes)
    $cashClasses = @('CASH', 'MONEY MARKET', 'FX FORWARD', 'CURRENCY', 'CASH & EQUIVALENTS')
    $cashPositions = $positions | Where-Object {
        $_.AssetClass -in $cashClasses -or $_.Description -match '(?i)cash|money market|sweep'
    }
    $nonCashPositions = $positions | Where-Object {
        $_ -notin $cashPositions
    }

    # build cash summary by currency
    $cashSummary = $cashPositions | Group-Object Currency | ForEach-Object {
        [PSCustomObject]@{
            Source     = $positions[0].Source
            Currency   = $_.Name
            Settled    = ($_.Group | Measure-Object -Property MarketValue -Sum).Sum
            Pending    = 0  # admin usually doesn't break this out
            Total      = ($_.Group | Measure-Object -Property MarketValue -Sum).Sum
            FXRate     = 0
        }
    }

    return @{
        Positions = $nonCashPositions
        Cash      = $cashSummary
        AllData   = $positions
    }
}

function Import-CustodianStatement {
    param(
        [string]$FilePath,
        [hashtable]$Config
    )

    $format = Detect-FileFormat -FilePath $FilePath -FormatRules $Config.FormatDetection
    if (-not $format) {
        throw "Cannot detect custodian file format for: $FilePath"
    }

    Write-Host "  Detected custodian format: $format"

    $positions = switch ($format) {
        'BNY'         { Import-BNYFormat -FilePath $FilePath }
        'StateStreet' { Import-StateStreetFormat -FilePath $FilePath }
        'JPM'         { Import-JPMFormat -FilePath $FilePath }
        default       { throw "Unsupported custodian format: $format" }
    }

    # same cash extraction logic
    $cashClasses = @('CASH', 'MONEY MARKET', 'FX FORWARD', 'CURRENCY', 'CASH & EQUIVALENTS')
    $cashPositions = $positions | Where-Object {
        $_.AssetClass -in $cashClasses -or $_.Description -match '(?i)cash|money market|sweep'
    }
    $nonCashPositions = $positions | Where-Object {
        $_ -notin $cashPositions
    }

    $cashSummary = $cashPositions | Group-Object Currency | ForEach-Object {
        [PSCustomObject]@{
            Source     = $positions[0].Source
            Currency   = $_.Name
            Settled    = ($_.Group | Measure-Object -Property MarketValue -Sum).Sum
            Pending    = 0
            Total      = ($_.Group | Measure-Object -Property MarketValue -Sum).Sum
            FXRate     = 0
        }
    }

    return @{
        Positions = $nonCashPositions
        Cash      = $cashSummary
        AllData   = $positions
    }
}

function Import-InternalBooks {
    param(
        [string]$FilePath
    )

    # internal books are usually a simple CSV export from the GL
    $raw = Import-Csv -Path $FilePath

    $positions = @()
    $cash = @()

    foreach ($row in $raw) {
        # figure out the security ID column - could be named various things
        $secId = ''
        $idType = 'CUSIP'
        foreach ($prop in @('CUSIP', 'SecurityId', 'Security ID', 'Identifier', 'ISIN')) {
            if ($row.PSObject.Properties[$prop] -and $row.$prop) {
                $secId = $row.$prop
                if ($prop -eq 'ISIN') { $idType = 'ISIN' }
                break
            }
        }

        # figure out quantity column
        $qty = 0
        foreach ($prop in @('Shares', 'Quantity', 'Units', 'Position', 'Shares/Par')) {
            if ($row.PSObject.Properties[$prop] -and $row.$prop) {
                $qty = [decimal]($row.$prop -replace '[,\s]', '')
                break
            }
        }

        # figure out MV column
        $mv = 0
        foreach ($prop in @('Market Value', 'MarketValue', 'MV', 'Value', 'Market Value (Base)')) {
            if ($row.PSObject.Properties[$prop] -and $row.$prop) {
                $mv = [decimal]($row.$prop -replace '[,\s$]', '')
                break
            }
        }

        $desc = ''
        foreach ($prop in @('Description', 'Security Description', 'Security Name', 'Name')) {
            if ($row.PSObject.Properties[$prop] -and $row.$prop) {
                $desc = $row.$prop
                break
            }
        }

        $ccy = 'USD'
        foreach ($prop in @('Currency', 'Ccy', 'CCY')) {
            if ($row.PSObject.Properties[$prop] -and $row.$prop) {
                $ccy = Normalize-Currency $row.$prop
                break
            }
        }

        # check if this is a cash entry
        $isCash = $desc -match '(?i)cash|money market|sweep' -or
                  ($row.PSObject.Properties['AssetClass'] -and $row.AssetClass -match '(?i)cash')

        $normalized = Normalize-SecurityId -RawId $secId -IdType $idType

        $obj = [PSCustomObject]@{
            Source         = 'Internal'
            FundName       = ''
            SecurityId     = $normalized
            SecurityIdType = $idType
            ISIN           = ''
            SEDOL          = ''
            Ticker         = ''
            Description    = $desc
            Shares         = $qty
            MarketValue    = $mv
            LocalMV        = $null
            Currency       = $ccy
            CostBasis      = 0
            UnrealizedPnL  = 0
            Price          = 0
            AccruedIncome  = 0
            AssetClass     = ''
        }

        # fill in what we can
        foreach ($prop in @('Cost', 'CostBasis', 'Cost Basis', 'Cost (Base)')) {
            if ($row.PSObject.Properties[$prop] -and $row.$prop) {
                $obj.CostBasis = [decimal]($row.$prop -replace '[,\s$]', '')
                break
            }
        }
        foreach ($prop in @('Unrealized', 'Unrealized P&L', 'Unrealized G/L', 'UnrealizedPnL')) {
            if ($row.PSObject.Properties[$prop] -and $row.$prop) {
                $obj.UnrealizedPnL = [decimal]($row.$prop -replace '[,\s$]', '')
                break
            }
        }
        foreach ($prop in @('Accrued', 'Accrued Income', 'Accrued Interest', 'AccruedIncome')) {
            if ($row.PSObject.Properties[$prop] -and $row.$prop) {
                $obj.AccruedIncome = [decimal]($row.$prop -replace '[,\s$]', '')
                break
            }
        }

        if ($isCash) {
            $cash += $obj
        } else {
            $positions += $obj
        }
    }

    # summarize cash by currency
    $cashSummary = @()
    if ($cash.Count -gt 0) {
        $cashSummary = $cash | Group-Object Currency | ForEach-Object {
            [PSCustomObject]@{
                Source   = 'Internal'
                Currency = $_.Name
                Settled  = ($_.Group | Measure-Object -Property MarketValue -Sum).Sum
                Pending  = 0
                Total    = ($_.Group | Measure-Object -Property MarketValue -Sum).Sum
                FXRate   = 0
            }
        }
    }

    return @{
        Positions = $positions
        Cash      = $cashSummary
        AllData   = $positions + $cash
    }
}

function Compare-Positions {
    param(
        [array]$AdminPositions,
        [array]$CustodianPositions,
        [array]$InternalPositions,
        [hashtable]$Tolerance
    )

    $results = @()

    # build lookup tables by security ID
    $adminLookup = @{}
    foreach ($p in $AdminPositions) {
        if ($p.SecurityId) { $adminLookup[$p.SecurityId] = $p }
    }

    $custLookup = @{}
    foreach ($p in $CustodianPositions) {
        if ($p.SecurityId) { $custLookup[$p.SecurityId] = $p }
    }

    $internalLookup = @{}
    if ($InternalPositions) {
        foreach ($p in $InternalPositions) {
            if ($p.SecurityId) { $internalLookup[$p.SecurityId] = $p }
        }
    }

    # get all unique security IDs across all sources
    $allIds = @()
    $allIds += $adminLookup.Keys
    $allIds += $custLookup.Keys
    if ($InternalPositions) { $allIds += $internalLookup.Keys }
    $allIds = $allIds | Select-Object -Unique | Sort-Object

    foreach ($secId in $allIds) {
        $admin = $adminLookup[$secId]
        $cust = $custLookup[$secId]
        $internal = if ($InternalPositions) { $internalLookup[$secId] } else { $null }

        # get description from whichever source has it
        $desc = if ($admin) { $admin.Description } elseif ($cust) { $cust.Description } elseif ($internal) { $internal.Description } else { '' }
        $ccy = if ($admin) { $admin.Currency } elseif ($cust) { $cust.Currency } else { 'USD' }

        $adminShares = if ($admin) { $admin.Shares } else { 0 }
        $custShares = if ($cust) { $cust.Shares } else { 0 }
        $intShares = if ($internal) { $internal.Shares } else { 0 }

        $adminMV = if ($admin) { $admin.MarketValue } else { 0 }
        $custMV = if ($cust) { $cust.MarketValue } else { 0 }
        $intMV = if ($internal) { $internal.MarketValue } else { 0 }

        $adminCost = if ($admin) { $admin.CostBasis } else { 0 }
        $custCost = if ($cust) { $cust.CostBasis } else { 0 }

        $adminPnL = if ($admin) { $admin.UnrealizedPnL } else { 0 }
        $custPnL = if ($cust) { $cust.UnrealizedPnL } else { 0 }

        $shareDiffAC = $adminShares - $custShares
        $mvDiffAC = $adminMV - $custMV
        $costDiff = $adminCost - $custCost
        $pnlDiff = $adminPnL - $custPnL

        # determine if there's a break
        $hasBreak = $false
        if ([Math]::Abs($shareDiffAC) -gt $Tolerance.Shares) { $hasBreak = $true }
        if ([Math]::Abs($mvDiffAC) -gt $Tolerance.Position) { $hasBreak = $true }

        # position exists in one source but not the other = always a break
        if (($admin -and -not $cust) -or (-not $admin -and $cust)) { $hasBreak = $true }

        $rec = [PSCustomObject]@{
            SecurityId      = $secId
            Description     = $desc
            Currency        = $ccy
            AdminShares     = $adminShares
            CustodianShares = $custShares
            InternalShares  = $intShares
            ShareDiffAC     = $shareDiffAC
            AdminMV         = $adminMV
            CustodianMV     = $custMV
            InternalMV      = $intMV
            MVDiffAC        = $mvDiffAC
            AdminCost       = $adminCost
            CustodianCost   = $custCost
            CostDiff        = $costDiff
            PnLDiff         = $pnlDiff
            HasBreak        = $hasBreak
            BreakType       = if ($hasBreak) {
                                if (($admin -and -not $cust) -or (-not $admin -and $cust)) { 'Missing Position' }
                                elseif ([Math]::Abs($shareDiffAC) -gt $Tolerance.Shares) { 'Share Difference' }
                                else { 'Market Value' }
                              } else { '' }
        }

        $results += $rec
    }

    $breakCount = ($results | Where-Object { $_.HasBreak }).Count
    Write-Host "  Position rec: $($results.Count) positions, $breakCount breaks"

    return $results
}

function Compare-CashBalances {
    param(
        [array]$AdminCash,
        [array]$CustodianCash,
        [array]$InternalCash,
        [hashtable]$Tolerance
    )

    $results = @()

    # get all currencies
    $currencies = @()
    $currencies += ($AdminCash | ForEach-Object { $_.Currency })
    $currencies += ($CustodianCash | ForEach-Object { $_.Currency })
    if ($InternalCash) { $currencies += ($InternalCash | ForEach-Object { $_.Currency }) }
    $currencies = $currencies | Select-Object -Unique | Sort-Object

    foreach ($ccy in $currencies) {
        $adminEntry = $AdminCash | Where-Object { $_.Currency -eq $ccy }
        $custEntry = $CustodianCash | Where-Object { $_.Currency -eq $ccy }
        $intEntry = if ($InternalCash) { $InternalCash | Where-Object { $_.Currency -eq $ccy } } else { $null }

        $adminSettled = if ($adminEntry) { $adminEntry.Settled } else { 0 }
        $custSettled = if ($custEntry) { $custEntry.Settled } else { 0 }
        $adminPending = if ($adminEntry) { $adminEntry.Pending } else { 0 }
        $custPending = if ($custEntry) { $custEntry.Pending } else { 0 }
        $adminTotal = if ($adminEntry) { $adminEntry.Total } else { 0 }
        $custTotal = if ($custEntry) { $custEntry.Total } else { 0 }

        $settledDiff = $adminSettled - $custSettled
        $pendingDiff = $adminPending - $custPending
        $totalDiff = $adminTotal - $custTotal

        # FX rates - check if they're using different rates
        $fxAdmin = if ($adminEntry) { $adminEntry.FXRate } else { 0 }
        $fxCust = if ($custEntry) { $custEntry.FXRate } else { 0 }
        $fxDiff = $fxAdmin - $fxCust

        $hasBreak = [Math]::Abs($totalDiff) -gt $Tolerance.Cash

        $results += [PSCustomObject]@{
            Currency        = $ccy
            AdminSettled    = $adminSettled
            CustodianSettled = $custSettled
            SettledDiff     = $settledDiff
            AdminPending    = $adminPending
            CustodianPending = $custPending
            PendingDiff     = $pendingDiff
            AdminTotal      = $adminTotal
            CustodianTotal  = $custTotal
            TotalDiff       = $totalDiff
            FXRateAdmin     = $fxAdmin
            FXRateCustodian = $fxCust
            FXDiff          = $fxDiff
            HasBreak        = $hasBreak
        }
    }

    $breakCount = ($results | Where-Object { $_.HasBreak }).Count
    Write-Host "  Cash rec: $($results.Count) currencies, $breakCount breaks"

    return $results
}

function Compare-Accruals {
    param(
        [array]$AdminPositions,
        [array]$CustodianPositions,
        [hashtable]$Tolerance
    )

    $results = @()

    # only compare positions that have accrued income
    $adminAccruals = $AdminPositions | Where-Object { $_.AccruedIncome -ne 0 }
    $custAccruals = $CustodianPositions | Where-Object { $_.AccruedIncome -ne 0 }

    $custLookup = @{}
    foreach ($p in $custAccruals) {
        if ($p.SecurityId) { $custLookup[$p.SecurityId] = $p }
    }

    foreach ($adminPos in $adminAccruals) {
        $custPos = $custLookup[$adminPos.SecurityId]

        $adminAccrued = $adminPos.AccruedIncome
        $custAccrued = if ($custPos) { $custPos.AccruedIncome } else { 0 }
        $diff = $adminAccrued - $custAccrued

        if ([Math]::Abs($diff) -gt $Tolerance.Accrual) {
            $results += [PSCustomObject]@{
                SecurityId    = $adminPos.SecurityId
                Description   = $adminPos.Description
                AdminAccrual  = $adminAccrued
                CustAccrual   = $custAccrued
                Difference    = $diff
            }
        }
    }

    if ($results.Count -gt 0) {
        Write-Host "  Accrual breaks: $($results.Count)" -ForegroundColor Yellow
    }

    return $results
}

function Get-NAVBreaks {
    param(
        [array]$PositionRec,
        [array]$CashRec,
        [array]$AccrualRec
    )

    $breaks = @()

    # position breaks
    foreach ($pos in ($PositionRec | Where-Object { $_.HasBreak })) {
        $breaks += [PSCustomObject]@{
            SecurityId  = $pos.SecurityId
            Description = $pos.Description
            BreakType   = $pos.BreakType
            Amount      = $pos.MVDiffAC
        }
    }

    # cash breaks
    foreach ($cash in ($CashRec | Where-Object { $_.HasBreak })) {
        $breaks += [PSCustomObject]@{
            SecurityId  = "CASH-$($cash.Currency)"
            Description = "Cash - $($cash.Currency)"
            BreakType   = 'Cash'
            Amount      = $cash.TotalDiff
        }
    }

    # accrual breaks
    foreach ($acc in $AccrualRec) {
        $breaks += [PSCustomObject]@{
            SecurityId  = $acc.SecurityId
            Description = $acc.Description
            BreakType   = 'Accrual'
            Amount      = $acc.Difference
        }
    }

    return $breaks
}

function Build-NAVSummary {
    param(
        [hashtable]$AdminData,
        [hashtable]$CustodianData,
        [hashtable]$InternalData
    )

    # calculate totals from each source
    $adminLongMV = ($AdminData.Positions | Where-Object { $_.Shares -gt 0 } | Measure-Object -Property MarketValue -Sum).Sum
    $adminShortMV = ($AdminData.Positions | Where-Object { $_.Shares -lt 0 } | Measure-Object -Property MarketValue -Sum).Sum
    $adminCashTotal = ($AdminData.Cash | Measure-Object -Property Total -Sum).Sum
    $adminAccruals = ($AdminData.Positions | Measure-Object -Property AccruedIncome -Sum).Sum
    if (-not $adminLongMV) { $adminLongMV = 0 }
    if (-not $adminShortMV) { $adminShortMV = 0 }
    if (-not $adminCashTotal) { $adminCashTotal = 0 }
    if (-not $adminAccruals) { $adminAccruals = 0 }

    $custLongMV = ($CustodianData.Positions | Where-Object { $_.Shares -gt 0 } | Measure-Object -Property MarketValue -Sum).Sum
    $custShortMV = ($CustodianData.Positions | Where-Object { $_.Shares -lt 0 } | Measure-Object -Property MarketValue -Sum).Sum
    $custCashTotal = ($CustodianData.Cash | Measure-Object -Property Total -Sum).Sum
    $custAccruals = ($CustodianData.Positions | Measure-Object -Property AccruedIncome -Sum).Sum
    if (-not $custLongMV) { $custLongMV = 0 }
    if (-not $custShortMV) { $custShortMV = 0 }
    if (-not $custCashTotal) { $custCashTotal = 0 }
    if (-not $custAccruals) { $custAccruals = 0 }

    # internal - might be null
    $intLongMV = 0; $intShortMV = 0; $intCashTotal = 0; $intAccruals = 0
    if ($InternalData) {
        $intLongMV = ($InternalData.Positions | Where-Object { $_.Shares -gt 0 } | Measure-Object -Property MarketValue -Sum).Sum
        $intShortMV = ($InternalData.Positions | Where-Object { $_.Shares -lt 0 } | Measure-Object -Property MarketValue -Sum).Sum
        $intCashTotal = ($InternalData.Cash | Measure-Object -Property Total -Sum).Sum
        $intAccruals = ($InternalData.Positions | Measure-Object -Property AccruedIncome -Sum).Sum
        if (-not $intLongMV) { $intLongMV = 0 }
        if (-not $intShortMV) { $intShortMV = 0 }
        if (-not $intCashTotal) { $intCashTotal = 0 }
        if (-not $intAccruals) { $intAccruals = 0 }
    }

    $adminTotalAssets = $adminLongMV + $adminCashTotal + $adminAccruals
    $custTotalAssets = $custLongMV + $custCashTotal + $custAccruals
    $intTotalAssets = $intLongMV + $intCashTotal + $intAccruals

    # short positions are liabilities
    $adminTotalLiab = [Math]::Abs($adminShortMV)
    $custTotalLiab = [Math]::Abs($custShortMV)
    $intTotalLiab = [Math]::Abs($intShortMV)

    $adminNetAssets = $adminTotalAssets - $adminTotalLiab
    $custNetAssets = $custTotalAssets - $custTotalLiab
    $intNetAssets = $intTotalAssets - $intTotalLiab

    return @{
        AdminTotalLong     = $adminLongMV
        CustodianTotalLong = $custLongMV
        InternalTotalLong  = $intLongMV
        DiffTotalLong      = $adminLongMV - $custLongMV

        AdminTotalShort     = $adminShortMV
        CustodianTotalShort = $custShortMV
        InternalTotalShort  = $intShortMV
        DiffTotalShort      = $adminShortMV - $custShortMV

        AdminTotalCash     = $adminCashTotal
        CustodianTotalCash = $custCashTotal
        InternalTotalCash  = $intCashTotal
        DiffTotalCash      = $adminCashTotal - $custCashTotal

        AdminAccruals      = $adminAccruals
        CustodianAccruals  = $custAccruals
        InternalAccruals   = $intAccruals
        DiffAccruals       = $adminAccruals - $custAccruals

        AdminOtherAssets     = 0  # placeholder - could add other asset types
        CustodianOtherAssets = 0
        InternalOtherAssets  = 0
        DiffOtherAssets      = 0

        AdminTotalAssets     = $adminTotalAssets
        CustodianTotalAssets = $custTotalAssets
        InternalTotalAssets  = $intTotalAssets
        DiffTotalAssets      = $adminTotalAssets - $custTotalAssets

        AdminTotalLiab     = $adminTotalLiab
        CustodianTotalLiab = $custTotalLiab
        InternalTotalLiab  = $intTotalLiab
        DiffTotalLiab      = $adminTotalLiab - $custTotalLiab

        AdminNetAssets     = $adminNetAssets
        CustodianNetAssets = $custNetAssets
        InternalNetAssets  = $intNetAssets
        DiffNetAssets      = $adminNetAssets - $custNetAssets

        # shares outstanding and NAV/share would come from the NAV package header
        # not from position data - set to 0 as placeholder
        AdminShares         = 0
        CustodianShares     = 0
        InternalShares      = 0
        DiffShares          = 0

        AdminNAVPerShare     = 0
        CustodianNAVPerShare = 0
        InternalNAVPerShare  = 0
        DiffNAVPerShare      = 0
    }
}
