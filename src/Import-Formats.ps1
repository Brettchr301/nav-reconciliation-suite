#Requires -Version 5.1

<#
.SYNOPSIS
    Format-specific importers for admin and custodian files.
.DESCRIPTION
    Each function handles the quirks of a specific administrator or custodian's
    file format and normalizes it into a common schema for reconciliation.
#>

function Import-SEIFormat {
    param(
        [Parameter(Mandatory)]
        [string]$FilePath
    )

    $raw = Import-Csv -Path $FilePath

    # SEI puts summary rows at the bottom, filter those out
    $positions = $raw | Where-Object { $_.'CUSIP' -ne '' -and $_.'CUSIP' -ne $null }

    $results = @()
    foreach ($row in $positions) {
        $secId = Normalize-SecurityId -RawId $row.'CUSIP' -IdType 'CUSIP'

        $obj = [PSCustomObject]@{
            Source         = 'SEI'
            FundName       = $row.'Fund Name'
            SecurityId     = $secId
            SecurityIdType = 'CUSIP'
            ISIN           = ''
            SEDOL          = ''
            Ticker         = if ($row.PSObject.Properties['Ticker']) { $row.'Ticker' } else { '' }
            Description    = $row.'Security Description'
            Shares         = [decimal]($row.'Shares/Par' -replace '[,\s]', '')
            MarketValue    = [decimal]($row.'Market Value (Base)' -replace '[,\s$]', '')
            LocalMV        = if ($row.PSObject.Properties['Market Value (Local)']) {
                                [decimal]($row.'Market Value (Local)' -replace '[,\s$]', '')
                             } else { $null }
            Currency       = if ($row.PSObject.Properties['Currency']) { Normalize-Currency $row.'Currency' } else { 'USD' }
            CostBasis      = if ($row.PSObject.Properties['Cost (Base)']) {
                                [decimal]($row.'Cost (Base)' -replace '[,\s$]', '')
                             } else { 0 }
            UnrealizedPnL  = if ($row.PSObject.Properties['Unrealized G/L']) {
                                [decimal]($row.'Unrealized G/L' -replace '[,\s$]', '')
                             } else { 0 }
            Price           = if ($row.PSObject.Properties['Price']) {
                                [decimal]($row.'Price' -replace '[,\s$]', '')
                             } else { 0 }
            AccruedIncome   = if ($row.PSObject.Properties['Accrued Income']) {
                                [decimal]($row.'Accrued Income' -replace '[,\s$]', '')
                             } else { 0 }
            AssetClass      = if ($row.PSObject.Properties['Asset Type']) { $row.'Asset Type' } else { '' }
        }
        $results += $obj
    }

    return $results
}

function Import-SSCFormat {
    param(
        [Parameter(Mandatory)]
        [string]$FilePath
    )

    $raw = Import-Csv -Path $FilePath

    $results = @()
    foreach ($row in $raw) {
        # SSC uses ISIN as primary identifier
        $isin = $row.'ISIN'
        $secId = if ($isin) { Normalize-SecurityId -RawId $isin -IdType 'ISIN' } else { '' }

        # try to get CUSIP from instrument ID if it looks like one
        $instrumentId = $row.'Instrument ID'
        $cusip = ''
        if ($instrumentId -match '^\d{9}$') {
            $cusip = Normalize-SecurityId -RawId $instrumentId -IdType 'CUSIP'
        }

        $obj = [PSCustomObject]@{
            Source         = 'SSC'
            FundName       = $row.'Portfolio'
            SecurityId     = if ($cusip) { $cusip } else { $secId }
            SecurityIdType = if ($cusip) { 'CUSIP' } else { 'ISIN' }
            ISIN           = $isin
            SEDOL          = if ($row.PSObject.Properties['SEDOL']) { $row.'SEDOL' } else { '' }
            Ticker         = if ($row.PSObject.Properties['Ticker']) { $row.'Ticker' } else { '' }
            Description    = $row.'Security Description'
            Shares         = [decimal]($row.'Quantity' -replace '[,\s]', '')
            MarketValue    = [decimal]($row.'Base Market Value' -replace '[,\s$]', '')
            LocalMV        = [decimal]($row.'Local Market Value' -replace '[,\s$]', '')
            Currency       = Normalize-Currency $row.'Currency'
            CostBasis      = if ($row.PSObject.Properties['Base Cost']) {
                                [decimal]($row.'Base Cost' -replace '[,\s$]', '')
                             } else { 0 }
            UnrealizedPnL  = if ($row.PSObject.Properties['Unrealized P&L']) {
                                [decimal]($row.'Unrealized P&L' -replace '[,\s$]', '')
                             } else { 0 }
            Price           = if ($row.PSObject.Properties['Market Price']) {
                                [decimal]($row.'Market Price' -replace '[,\s$]', '')
                             } else { 0 }
            AccruedIncome   = if ($row.PSObject.Properties['Accrued Interest']) {
                                [decimal]($row.'Accrued Interest' -replace '[,\s$]', '')
                             } else { 0 }
            AssetClass      = if ($row.PSObject.Properties['Asset Class']) { $row.'Asset Class' } else { '' }
        }
        $results += $obj
    }

    return $results
}

function Import-CitcoFormat {
    param(
        [Parameter(Mandatory)]
        [string]$FilePath
    )

    $raw = Import-Csv -Path $FilePath

    $results = @()
    foreach ($row in $raw) {
        # Citco's identifier column could be CUSIP, ISIN, or SEDOL - have to guess
        $rawId = $row.'Identifier'
        $idType = 'CUSIP'  # default
        if ($rawId -match '^[A-Z]{2}\w{10}$') { $idType = 'ISIN' }
        elseif ($rawId -match '^[B-Z0-9]{7}$') { $idType = 'SEDOL' }

        $secId = Normalize-SecurityId -RawId $rawId -IdType $idType

        $obj = [PSCustomObject]@{
            Source         = 'Citco'
            FundName       = $row.'Fund'
            SecurityId     = $secId
            SecurityIdType = $idType
            ISIN           = if ($idType -eq 'ISIN') { $rawId } else { '' }
            SEDOL          = if ($idType -eq 'SEDOL') { $rawId } else { '' }
            Ticker         = if ($row.PSObject.Properties['Ticker Symbol']) { $row.'Ticker Symbol' } else { '' }
            Description    = $row.'Security Name'
            Shares         = [decimal]($row.'Position' -replace '[,\s]', '')
            MarketValue    = [decimal]($row.'Market Value USD' -replace '[,\s$]', '')
            LocalMV        = if ($row.PSObject.Properties['Market Value Local']) {
                                [decimal]($row.'Market Value Local' -replace '[,\s$]', '')
                             } else { $null }
            Currency       = if ($row.PSObject.Properties['Ccy']) { Normalize-Currency $row.'Ccy' } else { 'USD' }
            CostBasis      = if ($row.PSObject.Properties['Cost USD']) {
                                [decimal]($row.'Cost USD' -replace '[,\s$]', '')
                             } else { 0 }
            UnrealizedPnL  = if ($row.PSObject.Properties['Unrealized P/L']) {
                                [decimal]($row.'Unrealized P/L' -replace '[,\s$]', '')
                             } else { 0 }
            Price           = [decimal]($row.'Price' -replace '[,\s$]', '')
            AccruedIncome   = if ($row.PSObject.Properties['Accrued']) {
                                [decimal]($row.'Accrued' -replace '[,\s$]', '')
                             } else { 0 }
            AssetClass      = if ($row.PSObject.Properties['Type']) { $row.'Type' } else { '' }
        }
        $results += $obj
    }

    return $results
}

function Import-BNYFormat {
    <#
    .SYNOPSIS
        Import BNY Mellon custodian statement
    .DESCRIPTION
        BNY files typically come as XLSX. This function handles their format
        which sometimes has merged header rows and a footer with totals.
    #>
    param(
        [Parameter(Mandatory)]
        [string]$FilePath
    )

    # BNY sends xlsx most of the time
    if ($FilePath -match '\.xlsx?$') {
        $raw = Import-Excel -Path $FilePath
    } else {
        $raw = Import-Csv -Path $FilePath
    }

    # BNY sometimes has blank rows and total rows - skip them
    $positions = $raw | Where-Object {
        $_.'CUSIP/ISIN' -ne $null -and
        $_.'CUSIP/ISIN' -ne '' -and
        $_.'CUSIP/ISIN' -notmatch 'Total|Grand Total'
    }

    $results = @()
    foreach ($row in $positions) {
        $rawId = $row.'CUSIP/ISIN' -replace '\s', ''
        # BNY puts both CUSIP and ISIN in same column, figure out which
        $idType = 'CUSIP'
        if ($rawId.Length -eq 12 -and $rawId -match '^[A-Z]{2}') { $idType = 'ISIN' }

        $secId = Normalize-SecurityId -RawId $rawId -IdType $idType

        $obj = [PSCustomObject]@{
            Source         = 'BNY'
            FundName       = $row.'Account'
            SecurityId     = $secId
            SecurityIdType = $idType
            ISIN           = if ($idType -eq 'ISIN') { $rawId } else { '' }
            SEDOL          = ''
            Ticker         = ''
            Description    = $row.'Asset Description'
            Shares         = [decimal]($row.'Settled Quantity' -replace '[,\s]', '')
            MarketValue    = [decimal]($row.'Market Value' -replace '[,\s$]', '')
            LocalMV        = if ($row.PSObject.Properties['Local Market Value']) {
                                [decimal]($row.'Local Market Value' -replace '[,\s$]', '')
                             } else { $null }
            Currency       = if ($row.PSObject.Properties['Currency']) { Normalize-Currency $row.'Currency' } else { 'USD' }
            CostBasis      = if ($row.PSObject.Properties['Cost']) {
                                [decimal]($row.'Cost' -replace '[,\s$]', '')
                             } else { 0 }
            UnrealizedPnL  = if ($row.PSObject.Properties['Unrealized Gain/Loss']) {
                                [decimal]($row.'Unrealized Gain/Loss' -replace '[,\s$]', '')
                             } else { 0 }
            Price           = if ($row.PSObject.Properties['Price']) {
                                [decimal]($row.'Price' -replace '[,\s$]', '')
                             } else { 0 }
            AccruedIncome   = if ($row.PSObject.Properties['Accrued Interest']) {
                                [decimal]($row.'Accrued Interest' -replace '[,\s$]', '')
                             } else { 0 }
            AssetClass      = if ($row.PSObject.Properties['Asset Type']) { $row.'Asset Type' } else { '' }
        }
        $results += $obj
    }

    return $results
}

function Import-StateStreetFormat {
    param(
        [Parameter(Mandatory)]
        [string]$FilePath
    )

    if ($FilePath -match '\.xlsx?$') {
        $raw = Import-Excel -Path $FilePath
    } else {
        $raw = Import-Csv -Path $FilePath
    }

    $positions = $raw | Where-Object { $_.'Security ID' -ne '' -and $_.'Security ID' -ne $null }

    $results = @()
    foreach ($row in $positions) {
        $rawId = $row.'Security ID' -replace '\s', ''
        # State Street uses CUSIP for US, ISIN for international
        $idType = 'CUSIP'
        if ($rawId.Length -gt 9) { $idType = 'ISIN' }

        $secId = Normalize-SecurityId -RawId $rawId -IdType $idType

        $obj = [PSCustomObject]@{
            Source         = 'StateStreet'
            FundName       = $row.'Portfolio Code'
            SecurityId     = $secId
            SecurityIdType = $idType
            ISIN           = if ($idType -eq 'ISIN') { $rawId } else { '' }
            SEDOL          = if ($row.PSObject.Properties['SEDOL']) { $row.'SEDOL' } else { '' }
            Ticker         = if ($row.PSObject.Properties['Ticker']) { $row.'Ticker' } else { '' }
            Description    = $row.'Security Name'
            Shares         = [decimal]($row.'Held Units' -replace '[,\s]', '')
            MarketValue    = [decimal]($row.'Base Value' -replace '[,\s$]', '')
            LocalMV        = [decimal]($row.'Local Value' -replace '[,\s$]', '')
            Currency       = if ($row.PSObject.Properties['Local Currency']) { Normalize-Currency $row.'Local Currency' } else { 'USD' }
            CostBasis      = if ($row.PSObject.Properties['Base Cost']) {
                                [decimal]($row.'Base Cost' -replace '[,\s$]', '')
                             } else { 0 }
            UnrealizedPnL  = if ($row.PSObject.Properties['Unrealized G/L Base']) {
                                [decimal]($row.'Unrealized G/L Base' -replace '[,\s$]', '')
                             } else { 0 }
            Price           = if ($row.PSObject.Properties['Unit Price']) {
                                [decimal]($row.'Unit Price' -replace '[,\s$]', '')
                             } else { 0 }
            AccruedIncome   = if ($row.PSObject.Properties['Accrued Income']) {
                                [decimal]($row.'Accrued Income' -replace '[,\s$]', '')
                             } else { 0 }
            AssetClass      = if ($row.PSObject.Properties['Sec Type']) { $row.'Sec Type' } else { '' }
        }
        $results += $obj
    }

    return $results
}

function Import-JPMFormat {
    param(
        [Parameter(Mandatory)]
        [string]$FilePath
    )

    if ($FilePath -match '\.xlsx?$') {
        $raw = Import-Excel -Path $FilePath
    } else {
        $raw = Import-Csv -Path $FilePath
    }

    # JPM files tend to have a couple header/info rows before the data
    $positions = $raw | Where-Object { $_.'Sec ID' -ne '' -and $_.'Sec ID' -ne $null }

    $results = @()
    foreach ($row in $positions) {
        $rawId = $row.'Sec ID' -replace '\s', ''
        $idType = 'CUSIP'
        if ($rawId -match '^[A-Z]{2}\w{10}$') { $idType = 'ISIN' }

        $secId = Normalize-SecurityId -RawId $rawId -IdType $idType

        $results += [PSCustomObject]@{
            Source         = 'JPM'
            FundName       = $row.'Account Number'
            SecurityId     = $secId
            SecurityIdType = $idType
            ISIN           = if ($idType -eq 'ISIN') { $rawId } else { '' }
            SEDOL          = ''
            Ticker         = ''
            Description    = $row.'Description'
            Shares         = [decimal]($row.'Quantity' -replace '[,\s]', '')
            MarketValue    = [decimal]($row.'Market Val' -replace '[,\s$]', '')
            LocalMV        = if ($row.PSObject.Properties['Local Mkt Val']) {
                                [decimal]($row.'Local Mkt Val' -replace '[,\s$]', '')
                             } else { $null }
            Currency       = if ($row.PSObject.Properties['Ccy']) { Normalize-Currency $row.'Ccy' } else { 'USD' }
            CostBasis      = if ($row.PSObject.Properties['Cost Basis']) {
                                [decimal]($row.'Cost Basis' -replace '[,\s$]', '')
                             } else { 0 }
            UnrealizedPnL  = if ($row.PSObject.Properties['Unreal G/L']) {
                                [decimal]($row.'Unreal G/L' -replace '[,\s$]', '')
                             } else { 0 }
            Price           = if ($row.PSObject.Properties['Price']) {
                                [decimal]($row.'Price' -replace '[,\s$]', '')
                             } else { 0 }
            AccruedIncome   = if ($row.PSObject.Properties['Accr Int']) {
                                [decimal]($row.'Accr Int' -replace '[,\s$]', '')
                             } else { 0 }
            AssetClass      = if ($row.PSObject.Properties['Type']) { $row.'Type' } else { '' }
        }
    }

    return $results
}


# ---------- Helper functions ----------

function Normalize-SecurityId {
    <#
    .SYNOPSIS
        Normalize a security identifier for matching across sources.
    .DESCRIPTION
        Strips whitespace, leading zeros (for CUSIP), and standardizes format.
        CUSIP: 9 chars, strip check digit if 10th present
        ISIN: 12 chars, keep as-is but uppercase
        SEDOL: 7 chars
    #>
    param(
        [string]$RawId,
        [string]$IdType = 'CUSIP'
    )

    if ([string]::IsNullOrWhiteSpace($RawId)) { return '' }

    $cleaned = $RawId.Trim().ToUpper() -replace '\s', ''

    switch ($IdType) {
        'CUSIP' {
            # Some systems pad to 10 with a check digit, strip it
            if ($cleaned.Length -eq 10) {
                $cleaned = $cleaned.Substring(0, 9)
            }
            # strip leading zeros that some systems add (but keep if it's part of the ID like 00287Y109)
            # actually just trim spaces, leading zeros on CUSIPs are meaningful
            return $cleaned
        }
        'ISIN' {
            # ISIN is always 12 chars
            return $cleaned
        }
        'SEDOL' {
            return $cleaned
        }
        default {
            return $cleaned
        }
    }
}

function Normalize-Currency {
    param(
        [string]$CurrencyCode
    )

    if ([string]::IsNullOrWhiteSpace($CurrencyCode)) { return 'USD' }

    $code = $CurrencyCode.Trim().ToUpper()

    # handle common variations
    $map = @{
        'US'      = 'USD'
        'DOLLAR'  = 'USD'
        'US DOLLAR' = 'USD'
        'EURO'    = 'EUR'
        'POUND'   = 'GBP'
        'STERLING' = 'GBP'
        'YEN'     = 'JPY'
        'SWISS FRANC' = 'CHF'
        'CANADIAN' = 'CAD'
        'CAN'     = 'CAD'
        'AUS'     = 'AUD'
    }

    if ($map.ContainsKey($code)) {
        return $map[$code]
    }

    # if it's already a 3-letter code, just return it
    if ($code.Length -eq 3) { return $code }

    # fallback
    return $code
}

function Detect-FileFormat {
    <#
    .SYNOPSIS
        Auto-detect file format by examining column headers
    #>
    param(
        [Parameter(Mandatory)]
        [string]$FilePath,
        [hashtable]$FormatRules
    )

    # read first row to get headers
    if ($FilePath -match '\.xlsx?$') {
        try {
            $sample = Import-Excel -Path $FilePath -StartRow 1 -EndRow 1
        } catch {
            Write-Warning "Could not read Excel file: $FilePath"
            return $null
        }
    } else {
        try {
            $sample = Import-Csv -Path $FilePath | Select-Object -First 1
        } catch {
            Write-Warning "Could not read CSV file: $FilePath"
            return $null
        }
    }

    if ($null -eq $sample) { return $null }

    $headers = $sample.PSObject.Properties.Name

    # check filename patterns first (faster)
    $fileName = Split-Path $FilePath -Leaf
    foreach ($formatName in $FormatRules.Keys) {
        $rule = $FormatRules[$formatName]
        foreach ($pattern in $rule.FilePattern) {
            if ($fileName -like $pattern) {
                Write-Verbose "Detected format '$formatName' from filename pattern"
                return $formatName
            }
        }
    }

    # fall back to column header matching
    foreach ($formatName in $FormatRules.Keys) {
        $rule = $FormatRules[$formatName]
        $matchCount = 0
        foreach ($reqCol in $rule.RequiredColumns) {
            if ($headers -contains $reqCol) { $matchCount++ }
        }
        # if we match at least 80% of required columns, call it a match
        if ($matchCount -ge ($rule.RequiredColumns.Count * 0.8)) {
            Write-Verbose "Detected format '$formatName' from column headers ($matchCount/$($rule.RequiredColumns.Count) matched)"
            return $formatName
        }
    }

    Write-Warning "Could not auto-detect format. Headers found: $($headers -join ', ')"
    return $null
}
