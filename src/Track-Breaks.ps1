#Requires -Version 5.1

# Break tracking and aging across rec runs

function Import-PriorBreaks {
    param(
        [Parameter(Mandatory)]
        [string]$LogPath
    )

    if (-not (Test-Path $LogPath)) {
        Write-Verbose "No prior break log found at $LogPath - starting fresh"
        return @()
    }

    try {
        $breaks = Import-Csv -Path $LogPath
        # only return open breaks (not resolved)
        $openBreaks = $breaks | Where-Object { $_.Status -ne 'Resolved' -or
            ((Get-Date) - [datetime]$_.ResolvedDate).Days -le 30 }
        return $openBreaks
    }
    catch {
        Write-Warning "Error reading break log: $_"
        return @()
    }
}

function Age-Breaks {
    <#
    .SYNOPSIS
        Compare current breaks against prior breaks to determine aging status.
    .DESCRIPTION
        Matches breaks by SecurityId + BreakType. New breaks get status 'New',
        existing breaks get aged, and breaks that disappeared get marked 'Resolved'.
    #>
    param(
        [array]$CurrentBreaks,
        [array]$PriorBreaks,
        [int]$StaleDays = 5,
        [string]$RecDate
    )

    $today = if ($RecDate) { [datetime]$RecDate } else { Get-Date }
    $aged = @()

    # index prior breaks for lookup
    $priorLookup = @{}
    foreach ($pb in $PriorBreaks) {
        $key = "$($pb.SecurityId)|$($pb.BreakType)"
        $priorLookup[$key] = $pb
    }

    # process current breaks
    foreach ($break in $CurrentBreaks) {
        $key = "$($break.SecurityId)|$($break.BreakType)"

        if ($priorLookup.ContainsKey($key)) {
            $prior = $priorLookup[$key]
            $firstSeen = [datetime]$prior.FirstSeen
            $ageDays = ($today - $firstSeen).Days

            $status = if ($ageDays -ge $StaleDays) { 'Stale' } else { 'Aged' }

            $break | Add-Member -NotePropertyName 'FirstSeen' -NotePropertyValue $prior.FirstSeen -Force
            $break | Add-Member -NotePropertyName 'LastSeen' -NotePropertyValue $today.ToString('yyyy-MM-dd') -Force
            $break | Add-Member -NotePropertyName 'AgeDays' -NotePropertyValue $ageDays -Force
            $break | Add-Member -NotePropertyName 'Status' -NotePropertyValue $status -Force
            $break | Add-Member -NotePropertyName 'ResolvedDate' -NotePropertyValue '' -Force
            $break | Add-Member -NotePropertyName 'Comment' -NotePropertyValue $prior.Comment -Force

            # remove from lookup so we know what's left (resolved)
            $priorLookup.Remove($key)
        }
        else {
            # new break
            $break | Add-Member -NotePropertyName 'FirstSeen' -NotePropertyValue $today.ToString('yyyy-MM-dd') -Force
            $break | Add-Member -NotePropertyName 'LastSeen' -NotePropertyValue $today.ToString('yyyy-MM-dd') -Force
            $break | Add-Member -NotePropertyName 'AgeDays' -NotePropertyValue 0 -Force
            $break | Add-Member -NotePropertyName 'Status' -NotePropertyValue 'New' -Force
            $break | Add-Member -NotePropertyName 'ResolvedDate' -NotePropertyValue '' -Force
            $break | Add-Member -NotePropertyName 'Comment' -NotePropertyValue '' -Force
        }

        $aged += $break
    }

    # remaining items in priorLookup are resolved
    foreach ($key in $priorLookup.Keys) {
        $resolved = $priorLookup[$key]
        # keep the object but mark resolved
        $resolvedObj = [PSCustomObject]@{
            SecurityId   = $resolved.SecurityId
            Description  = $resolved.Description
            BreakType    = $resolved.BreakType
            Amount       = 0
            FirstSeen    = $resolved.FirstSeen
            LastSeen     = $resolved.LastSeen
            AgeDays      = (($today - [datetime]$resolved.FirstSeen).Days)
            Status       = 'Resolved'
            ResolvedDate = $today.ToString('yyyy-MM-dd')
            Comment      = $resolved.Comment
        }
        $aged += $resolvedObj
    }

    return $aged
}

function Export-BreakLog {
    param(
        [Parameter(Mandatory)]
        [array]$Breaks,
        [Parameter(Mandatory)]
        [string]$LogPath,
        [int]$ResolvedRetention = 30
    )

    # if log exists, read it and merge; otherwise just write
    $existingLog = @()
    if (Test-Path $LogPath) {
        $existingLog = Import-Csv -Path $LogPath
    }

    # purge old resolved entries from existing log
    $cutoff = (Get-Date).AddDays(-$ResolvedRetention)
    $existingLog = $existingLog | Where-Object {
        $_.Status -ne 'Resolved' -or
        ([string]::IsNullOrEmpty($_.ResolvedDate) -eq $false -and [datetime]$_.ResolvedDate -gt $cutoff)
    }

    # current breaks replace any matching entries in the log
    $updatedKeys = @{}
    foreach ($b in $Breaks) {
        $key = "$($b.SecurityId)|$($b.BreakType)"
        $updatedKeys[$key] = $true
    }

    # keep log entries that aren't being updated
    $kept = $existingLog | Where-Object {
        $key = "$($_.SecurityId)|$($_.BreakType)"
        -not $updatedKeys.ContainsKey($key)
    }

    $finalLog = @()
    $finalLog += $Breaks
    $finalLog += $kept

    $finalLog | Export-Csv -Path $LogPath -NoTypeInformation -Force
    Write-Verbose "Break log updated: $($Breaks.Count) current entries, $($kept.Count) historical entries"
}

function Get-BreakTrend {
    param(
        [Parameter(Mandatory)]
        [string]$LogPath,
        [int]$DaysBack = 30
    )

    if (-not (Test-Path $LogPath)) {
        Write-Warning "No break log found at $LogPath"
        return @()
    }

    $log = Import-Csv -Path $LogPath
    $cutoff = (Get-Date).AddDays(-$DaysBack)

    # group by LastSeen date to get daily break counts
    $dailyCounts = $log | Where-Object {
        $_.LastSeen -and [datetime]$_.LastSeen -ge $cutoff -and $_.Status -ne 'Resolved'
    } | Group-Object LastSeen | ForEach-Object {
        [PSCustomObject]@{
            Date       = $_.Name
            BreakCount = $_.Count
            TotalAmount = ($_.Group | Measure-Object -Property Amount -Sum).Sum
        }
    } | Sort-Object Date

    return $dailyCounts
}
