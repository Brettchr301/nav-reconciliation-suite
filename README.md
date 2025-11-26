# NAV Reconciliation Suite

PowerShell toolkit for automating daily and monthly NAV reconciliation. Compares fund administrator NAV packages against custodian/prime broker statements and internal books & records. Built for fund accounting teams that are tired of doing this in Excel every morning.

## What it does

- Parses NAV packages from major administrators (SEI, SS&C/GlobeOp, Citco)
- Parses custodian statements (BNY Mellon, State Street, JPM)
- Compares positions, market values, cash balances, accruals, and P&L
- Identifies breaks above configurable tolerance thresholds
- Outputs formatted Excel workbook with breaks highlighted in red
- Tracks break aging across days (new / aged / resolved)
- Sends email alerts when material breaks are found

## Requirements

- PowerShell 5.1+ (Windows) or PowerShell 7+ (cross-platform)
- ImportExcel module (`Install-Module ImportExcel`)
- Network access to file shares where admin/custodian drops files

## Quick Start

```powershell
# Basic daily rec - admin vs custodian
.\src\Reconcile-NAV.ps1 -AdminFile "\\server\nav\SEI_NAVPackage_20240315.csv" `
                        -CustodianFile "\\server\custody\BNY_Statement_20240315.xlsx" `
                        -OutputPath "C:\Recs\Output"

# Full three-way rec with internal books
.\src\Reconcile-NAV.ps1 -AdminFile "\\server\nav\SEI_NAVPackage_20240315.csv" `
                        -CustodianFile "\\server\custody\BNY_Statement_20240315.xlsx" `
                        -InternalFile "\\server\gl\InternalPositions_20240315.csv" `
                        -OutputPath "C:\Recs\Output" `
                        -RecDate "2024-03-15"

# Tighter tolerance for month-end
.\src\Reconcile-NAV.ps1 -AdminFile $adminFile `
                        -CustodianFile $custFile `
                        -InternalFile $internalFile `
                        -OutputPath "C:\Recs\MonthEnd" `
                        -Tolerance 0.001 `
                        -RecDate "2024-02-29"

# Just check positions with default tolerance
.\src\Reconcile-NAV.ps1 -AdminFile $adminFile -CustodianFile $custFile -OutputPath "C:\Recs"
```

## Output

The rec workbook contains these tabs:

| Tab | Contents |
|-----|----------|
| NAV Summary | High-level NAV comparison (total assets, liabilities, NAV/share) |
| Position Rec | Position-by-position comparison with breaks flagged |
| Cash Rec | Cash balances by currency |
| Break Summary | All breaks with aging status and trend |

Breaks above tolerance are highlighted red. Resolved breaks from prior days show in green.

## Configuration

Edit `src/Config.psd1` to set:
- Tolerance thresholds per comparison type
- Format auto-detection rules
- Security ID matching priority
- Email alert settings

## File Structure

```
src/
  Reconcile-NAV.ps1    - Main entry point
  Import-Formats.ps1   - Format-specific parsers for each admin/custodian
  Build-RecReport.ps1  - Excel report generation
  Track-Breaks.ps1     - Break aging and trend tracking
  Config.psd1          - Configuration settings
```

## Common Break Sources

From experience, most breaks come from:
1. **Trade date vs settlement date** differences between admin and custodian
2. **FX rate source** mismatches on multi-currency positions
3. **Accrual methodology** differences (30/360 vs actual/actual)
4. **Corporate action** timing (admin books it day of, custodian next day)
5. **Pricing source** differences (admin uses Bloomberg, custodian uses IDC)

## Notes

- The tool auto-detects file format based on column headers. If it can't detect, you'll get an error telling you what headers it found.
- CUSIP matching strips leading zeros and check digits before comparing.
- Multi-currency funds: FX breaks are called out separately since they cascade into position MV breaks.
- Break log is append-only CSV at `$OutputPath\break_log.csv`. Don't delete it or you lose aging history.
