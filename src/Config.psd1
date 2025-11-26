@{
    # Tolerance thresholds - breaks below these are ignored
    # Position tolerance is per-line, NAV tolerance is fund-level
    Tolerances = @{
        Position    = 0.01    # $0.01 for individual position MV
        Cash        = 0.50    # $0.50 for cash balances (rounding diffs are common)
        Accrual     = 1.00    # $1.00 for accruals - these always have small diffs
        NAV         = 0.01    # $0.01 for total NAV
        NAVPerShare = 0.0001  # NAV/share to 4 decimals
        Shares      = 0.001   # fractional share tolerance
        FXRate      = 0.0001  # FX rate tolerance
    }

    # How to auto-detect which format a file is
    # We check column headers in the file against these patterns
    FormatDetection = @{
        SEI = @{
            RequiredColumns = @('Fund Name', 'CUSIP', 'Security Description', 'Shares/Par', 'Market Value (Base)')
            FilePattern     = '*SEI*'
        }
        SSC = @{
            RequiredColumns = @('Portfolio', 'Instrument ID', 'ISIN', 'Quantity', 'Local Market Value', 'Base Market Value')
            FilePattern     = '*GlobeOp*', '*SS&C*', '*SSC*'
        }
        Citco = @{
            RequiredColumns = @('Fund', 'Identifier', 'Security Name', 'Position', 'Price', 'Market Value USD')
            FilePattern     = '*Citco*'
        }
        BNY = @{
            RequiredColumns = @('Account', 'CUSIP/ISIN', 'Asset Description', 'Settled Quantity', 'Market Value')
            FilePattern     = '*BNY*', '*Mellon*'
        }
        StateStreet = @{
            RequiredColumns = @('Portfolio Code', 'Security ID', 'Security Name', 'Held Units', 'Local Value', 'Base Value')
            FilePattern     = '*StateStreet*', '*STT*'
        }
        JPM = @{
            RequiredColumns = @('Account Number', 'Sec ID', 'Description', 'Quantity', 'Market Val')
            FilePattern     = '*JPM*', '*JPMorgan*'
        }
    }

    # When matching securities across sources, try these ID types in order
    SecurityIdPriority = @('CUSIP', 'ISIN', 'SEDOL', 'Ticker')

    # Output formatting
    Output = @{
        BreakHighlightColor  = 'Red'
        ResolvedColor        = 'Green'
        HeaderColor          = 'DarkBlue'
        FreezePanes          = $true
        AutoFilter           = $true
        NumberFormat_MV      = '#,##0.00'
        NumberFormat_Shares  = '#,##0.000'
        NumberFormat_NAV     = '#,##0.0000'
        NumberFormat_FX      = '#,##0.000000'
    }

    # Email alerts - set Enabled to $true and fill in SMTP details
    EmailNotification = @{
        Enabled       = $false
        SmtpServer    = 'smtp.company.com'
        From          = 'nav-rec@company.com'
        To            = @('fund-accounting@company.com')
        Subject       = 'NAV Rec Alert - Breaks Found'
        # Only email if breaks exceed this threshold (dollar amount)
        MaterialityThreshold = 100.00
    }

    # Break aging
    BreakTracking = @{
        LogFileName    = 'break_log.csv'
        # Breaks older than this many days get flagged as "stale"
        StaleDays      = 5
        # Keep resolved breaks in the log for this many days
        ResolvedRetention = 30
    }
}
