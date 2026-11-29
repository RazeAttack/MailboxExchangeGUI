#region ===== Start =====

if (-not $NoGui) { Show-StartSplash -Text 'Lade Exchange-Online-Modul (kann einige Sekunden dauern)...' }
try {
    if (-not (Initialize-ExoModule -Gui:(-not $NoGui))) { Close-StartSplash; exit 1 }
    Update-StartSplash 'Verbinde mit Exchange Online (ggf. Anmeldefenster beachten)...'
    $ConnInfo = Connect-EXOIfNeeded
    Update-StartSplash 'Lade Cache...'
    Import-AccessCache
    Update-StartSplash 'Starte Oberfläche...'
} catch {
    Close-StartSplash
    throw
}

if ($NoGui) {
    # Konsole: optional Delta-Update über das Audit-Log
    if ($DeltaUpdate -and $script:Cache -and (Test-CacheHasRooms) -and -not $RebuildCache) {
        Write-Host "Delta-Update über das Audit-Log..." -ForegroundColor Yellow
        $D = Update-CacheDelta
        Write-Progress -Activity 'Delta-Update' -Completed
        Write-Host (Format-DeltaReport $D) -ForegroundColor DarkGray
        Write-Host ''
    }
    # Konsole: automatischer Neuaufbau erst ab 24 h (GUI fragt bereits ab MaxCacheAgeHours)
    $TooOld    = (-not $script:Cache) -or (((Get-Date) - (Get-CacheTimestamp)).TotalHours -gt [Math]::Max($MaxCacheAgeHours, 24))
    $NeedBuild = $RebuildCache -or $TooOld -or (Test-FullSyncDue) -or (-not (Test-CacheHasRooms)) -or ($IncludeCalendar -and -not $script:Cache.HasCalendar)
    if ($NeedBuild) {
        $Why = if ($script:Cache -and (Test-FullSyncDue)) { "Vollabgleich fällig (älter als $(Get-MaxFullAgeDays) Tage)" } else { "einmalig" }
        Write-Host "Baue Cache komplett auf ($Why, dauert einige Minuten)..." -ForegroundColor Yellow
        $WithCal = [bool]($IncludeCalendar -or ($script:Cache -and $script:Cache.HasCalendar))
        Build-AccessCache -IncludeCalendar:$WithCal
        Write-Progress -Activity 'Cache aufbauen' -Completed
    }
    if (-not $User) { $User = Read-Host "Benutzer (UPN/E-Mail)" }
    $Res = Find-UserMailboxAccess -User $User
    Write-Progress -Activity 'Abfrage' -Completed
    Show-AccessConsole -Results $Res -User $User
    if ($ExportPath -and $Res) {
        $Res | Export-Csv -Path $ExportPath -NoTypeInformation -Encoding UTF8 -Delimiter ';'
        Write-Host "Export: $ExportPath" -ForegroundColor Green
    }
    return
}

#endregion

