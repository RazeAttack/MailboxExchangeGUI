#region ===== Modul: öffentliche Befehle =====

function Initialize-MailboxAccessSession {
    # Verbindung herstellen (falls nötig) und Cache laden
    param([switch]$RequireCache)
    if (-not (Initialize-ExoModule)) {
        throw "Das Modul 'ExchangeOnlineManagement' fehlt: Install-Module ExchangeOnlineManagement -Scope CurrentUser"
    }
    $null = Connect-EXOIfNeeded
    if (-not $script:Cache) { Import-AccessCache }
    if ($RequireCache -and -not $script:Cache) {
        throw "Kein Cache vorhanden. Bitte zuerst 'Update-MailboxAccessCache -Full' ausführen."
    }
    if ($RequireCache -and (Test-FullSyncDue)) {
        $Days = Get-MaxFullAgeDays
        Write-Warning "Der letzte Vollabgleich ist älter als $Days Tage. Delta-Updates ersetzen keinen Komplettabgleich - empfohlen: Update-MailboxAccessCache -Full"
    }
}

function Set-MailboxAccessOption {
    <#
    .SYNOPSIS
        Ändert Einstellungen des Moduls für die aktuelle Sitzung.
    .EXAMPLE
        Set-MailboxAccessOption -MaxFullAgeDays 3
    #>
    [CmdletBinding()]
    param(
        [string]$CachePath,
        [ValidateRange(1, 168)][int]$MaxCacheAgeHours,
        [ValidateRange(1, 90)][int]$MaxFullAgeDays
    )
    if ($PSBoundParameters.ContainsKey('CachePath'))        { $script:CachePath = $CachePath; $script:Cache = $null }
    if ($PSBoundParameters.ContainsKey('MaxCacheAgeHours')) { $script:MaxCacheAgeHours = $MaxCacheAgeHours }
    if ($PSBoundParameters.ContainsKey('MaxFullAgeDays'))   { $script:MaxFullAgeDays = $MaxFullAgeDays }
    Get-MailboxAccessOption
}

function Get-MailboxAccessOption {
    <#
    .SYNOPSIS
        Zeigt die aktuellen Einstellungen des Moduls.
    #>
    [CmdletBinding()]
    param()
    [PSCustomObject]@{
        Version          = $script:AppVersion
        CachePath        = $script:CachePath
        MaxCacheAgeHours = $script:MaxCacheAgeHours
        MaxFullAgeDays   = $script:MaxFullAgeDays
    }
}

function Connect-MailboxAccess {
    <#
    .SYNOPSIS
        Verbindet mit Exchange Online (falls nötig) und lädt den lokalen Cache.
    .EXAMPLE
        Connect-MailboxAccess
    #>
    [CmdletBinding()]
    param()
    if (-not (Initialize-ExoModule)) {
        throw "Das Modul 'ExchangeOnlineManagement' fehlt: Install-Module ExchangeOnlineManagement -Scope CurrentUser"
    }
    $null = Connect-EXOIfNeeded
    Import-AccessCache
    Get-MailboxAccessCacheInfo
}

function Get-MailboxAccessCacheInfo {
    <#
    .SYNOPSIS
        Zeigt Stand und Alter des Berechtigungs-Caches.
    #>
    [CmdletBinding()]
    param()
    if (-not $script:Cache -and $script:TenantId) { Import-AccessCache }
    if (-not $script:Cache) {
        return [PSCustomObject]@{ HasCache = $false; Info = 'Kein Cache vorhanden'; FullSyncDue = $true }
    }
    $LastDelta = $null
    if ($script:Cache.PSObject.Properties['LastDelta'] -and $script:Cache.LastDelta) { $LastDelta = [datetime]$script:Cache.LastDelta }
    [PSCustomObject]@{
        HasCache     = $true
        Mailboxes    = @($script:Cache.Mailboxes).Count
        LastFullSync = [datetime]$script:Cache.Created
        LastDelta    = $LastDelta
        HasCalendar  = [bool]$script:Cache.HasCalendar
        FullSyncDue  = [bool](Test-FullSyncDue)
        Failed       = @($script:Cache.Failed | Where-Object { $_ }).Count
        Info         = Get-CacheInfo
    }
}

function Update-MailboxAccessCache {
    <#
    .SYNOPSIS
        Aktualisiert den Berechtigungs-Cache: Delta über das Audit-Log oder Komplettaufbau.
    .DESCRIPTION
        Ohne -Full wird ein Delta-Update versucht. Ein Komplettaufbau erfolgt automatisch, wenn
        noch kein Cache existiert, das Audit-Log nicht verfügbar ist oder der letzte
        Vollabgleich älter als MaxFullAgeDays ist.
    .EXAMPLE
        Update-MailboxAccessCache
        Update-MailboxAccessCache -Full -IncludeCalendar
    #>
    [CmdletBinding()]
    param(
        [switch]$Full,
        [switch]$IncludeCalendar
    )
    Initialize-MailboxAccessSession
    $WithCal = [bool]($IncludeCalendar -or ($script:Cache -and $script:Cache.HasCalendar))
    $Reason  = if ($Full) { 'angefordert' }
               elseif (-not $script:Cache) { 'kein Cache vorhanden' }
               elseif (-not (Test-CacheHasRooms)) { 'Cache ohne Raumpostfach-Rechte' }
               elseif (Test-FullSyncDue) { "letzter Vollabgleich älter als $(Get-MaxFullAgeDays) Tage" }
               elseif ($IncludeCalendar -and -not $script:Cache.HasCalendar) { 'Kalenderrechte fehlen im Cache' }
               elseif (-not (Test-AuditAvailable)) { 'Audit-Log nicht verfügbar' }
               else { $null }

    if ($Reason) {
        Write-Verbose "Komplettaufbau: $Reason"
        Build-AccessCache -IncludeCalendar:$WithCal
        Write-Progress -Activity 'Cache aufbauen' -Completed
        $Info = Get-MailboxAccessCacheInfo
        $Info | Add-Member -NotePropertyName Mode -NotePropertyValue "Vollabgleich ($Reason)" -PassThru
    } else {
        $D = Update-CacheDelta
        Write-Progress -Activity 'Delta-Update' -Completed
        Write-Verbose (Format-DeltaReport $D)
        $D | Add-Member -NotePropertyName Mode -NotePropertyValue 'Delta' -PassThru
    }
}

function Get-MailboxAccess {
    <#
    .SYNOPSIS
        Auf welche Postfächer hat ein Benutzer Zugriff? (FullAccess, SendAs, SendOnBehalf, Kalender, Buchungsstellvertreter)
    .DESCRIPTION
        FullAccess, Kalender und Buchungsstellvertreter kommen aus dem Cache, SendAs und SendOnBehalf
        werden live abgefragt. Rechte über Gruppen (auch verschachtelt) stehen in der Spalte Quelle,
        aus dem lokalen AD synchronisierte Gruppen sind mit "(AD)" gekennzeichnet.
    .EXAMPLE
        Get-MailboxAccess -User max.mustermann@example.com
    .EXAMPLE
        'a@example.com', 'b@example.com' | Get-MailboxAccess | Export-Csv rechte.csv -NoTypeInformation
    .EXAMPLE
        Get-MailboxAccess max.mustermann@example.com -Live
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory, Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
        [Alias('UserPrincipalName', 'PrimarySmtpAddress', 'Identity')]
        [string[]]$User,
        # Betroffene Postfächer vorher live nachlesen (FullAccess, Kalender, Buchungsstellvertreter)
        [switch]$Live
    )
    begin { Initialize-MailboxAccessSession -RequireCache }
    process {
        foreach ($U in $User) {
            $Res = @(Find-UserMailboxAccess -User $U)
            if ($Live) {
                $Addrs = @($Res | Where-Object { $_.Adresse } | ForEach-Object { [string]$_.Adresse } | Select-Object -Unique)
                if ($Addrs.Count) {
                    $null = Update-CacheLive -Addresses $Addrs
                    $Res  = @(Find-UserMailboxAccess -User $U)
                }
            }
            Write-Progress -Activity 'Abfrage' -Completed
            foreach ($E in $Res) {
                $E | Add-Member -NotePropertyName Benutzer -NotePropertyValue $U -Force -PassThru
            }
        }
    }
}

function Get-MailboxAccessor {
    <#
    .SYNOPSIS
        Wer hat Zugriff auf ein Postfach?
    .EXAMPLE
        Get-MailboxAccessor -Mailbox servicedesk@example.com
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory, Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
        [Alias('PrimarySmtpAddress', 'Identity')]
        [string[]]$Mailbox
    )
    begin { Initialize-MailboxAccessSession -RequireCache }
    process {
        foreach ($M in $Mailbox) {
            $Res = Get-MailboxAccessors -Mailbox $M
            Write-Progress -Activity 'Postfach-Zugriff' -Completed
            foreach ($E in @($Res.Entries)) {
                $E | Add-Member -NotePropertyName Postfach -NotePropertyValue $Res.Name -Force -PassThru |
                     Add-Member -NotePropertyName PostfachAdresse -NotePropertyValue $Res.Address -Force -PassThru
            }
        }
    }
}

function Copy-MailboxAccess {
    <#
    .SYNOPSIS
        Überträgt die DIREKTEN Rechte eines Benutzers auf einen anderen (z. B. Onboarding nach Vorlage).
    .DESCRIPTION
        Rechte über Gruppen und vererbte Rechte werden nicht kopiert (Gruppenmitgliedschaft separat setzen).
    .EXAMPLE
        Copy-MailboxAccess -From vorlage@example.com -To neu@example.com -WhatIf
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')]
    param(
        [Parameter(Mandatory)][string]$From,
        [Parameter(Mandatory)][string]$To,
        [bool]$AutoMapping = $true
    )
    Initialize-MailboxAccessSession -RequireCache
    $Grantable = @('FullAccess', 'SendAs', 'SendOnBehalf', 'Kalender', 'Buchungsstellvertreter')
    $Src = @(Find-UserMailboxAccess -User $From)
    $Direct = @($Src | Where-Object { $_.Quelle -eq 'direkt' -and $_.Adresse -and $Grantable -contains [string]$_.Berechtigung })
    Write-Progress -Activity 'Abfrage' -Completed
    if ($Direct.Count -eq 0) { Write-Warning "Keine direkten Rechte bei $From gefunden."; return }

    $Items = @($Direct | Group-Object { [string]$_.Adresse } | ForEach-Object {
        $F   = $_.Group[0]
        $Cal = @($_.Group | Where-Object { $_.Berechtigung -eq 'Kalender' } | Select-Object -First 1)
        [PSCustomObject]@{
            Adresse      = [string]$F.Adresse
            Postfach     = [string]$F.Postfach
            IsRoom       = ([string]$F.Typ) -in 'Room', 'Equipment'
            Perms        = @($_.Group | ForEach-Object { [string]$_.Berechtigung } | Select-Object -Unique)
            CalendarRole = if ($Cal) { [string]$Cal[0].Rechte } else { '' }
        }
    })
    $Text = "$($Direct.Count) Berechtigung(en) auf $($Items.Count) Postfächern von $From"
    if ($PSCmdlet.ShouldProcess($To, "Rechte übertragen: $Text")) {
        $Conn = Get-ConnectionInformation -ErrorAction SilentlyContinue | Where-Object { $_.State -eq 'Connected' } | Select-Object -First 1
        $Rep  = @(Grant-UserMailboxAccess -User $To -Items $Items -Options @{ AutoMapping = $AutoMapping } -Admin ([string]$Conn.UserPrincipalName))
        Write-Progress -Activity 'Erteilen' -Completed
        $Rep
    } else {
        $Direct | Select-Object Postfach, Adresse, Berechtigung, Rechte
    }
}

function Remove-MailboxAccess {
    <#
    .SYNOPSIS
        Offboarding: entfernt alle direkten Postfachrechte eines Benutzers (mit Live-Prüfung und CSV-Nachweis).
    .DESCRIPTION
        1. Live-Prüfung der betroffenen Postfächer (mit -FullCheck: vollständiger Abgleich aller Postfächer)
        2. Nachweis-CSV im Ordner Offboarding
        3. Alle direkten Rechte entfernen
        4. Mit -RemoveCloudGroups: Mitgliedschaften in Cloud-Gruppen entfernen.
           Für aus dem lokalen AD synchronisierte Gruppen wird ein Skript mit Remove-ADGroupMember erzeugt.
        5. Verbleibenden Zugriff ausgeben
    .EXAMPLE
        Remove-MailboxAccess -User max.mustermann@example.com -WhatIf
    .EXAMPLE
        Remove-MailboxAccess -User max.mustermann@example.com -FullCheck -RemoveCloudGroups
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')]
    param(
        [Parameter(Mandatory, Position = 0)][string]$User,
        [switch]$FullCheck,
        [switch]$RemoveCloudGroups,
        [string]$Folder
    )
    Initialize-MailboxAccessSession -RequireCache
    $Pre    = @(Find-UserMailboxAccess -User $User)
    Write-Progress -Activity 'Abfrage' -Completed
    $Items  = @(ConvertTo-RemoveItems -Entries $Pre)
    $Groups = @($script:LastGroupInfo | Where-Object { $_ -and $_.Depth -eq 1 })
    $Cloud  = @($Groups | Where-Object { -not $_.IsDirSynced })
    $Ad     = @($Groups | Where-Object { $_.IsDirSynced })
    $What   = "$(@($Items | ForEach-Object { $_.Perms }).Count) direkte Rechte auf $($Items.Count) Postfächern entfernen" +
              $(if ($RemoveCloudGroups -and $Cloud.Count) { ", $($Cloud.Count) Cloud-Gruppen verlassen" } else { '' }) +
              $(if ($Ad.Count) { ", AD-Skript für $($Ad.Count) Gruppen erzeugen" } else { '' })

    if ($PSCmdlet.ShouldProcess($User, $What)) {
        $Conn = Get-ConnectionInformation -ErrorAction SilentlyContinue | Where-Object { $_.State -eq 'Connected' } | Select-Object -First 1
        $O = Invoke-Offboarding -User $User -FullCheck:$FullCheck -RemoveCloudGroups:$RemoveCloudGroups -Folder $Folder -Admin ([string]$Conn.UserPrincipalName)
        Write-Progress -Activity 'Offboarding' -Completed
        Write-Host (Format-OffboardReport $O)
        $O
    } else {
        foreach ($It in $Items) {
            [PSCustomObject]@{ Aktion = 'Recht entfernen'; Postfach = $It.Postfach; Adresse = $It.Adresse; Details = ($It.Perms -join ', ') }
        }
        foreach ($G in $Cloud) {
            $Act = if ($RemoveCloudGroups) { 'Cloud-Gruppe verlassen' } else { 'Cloud-Gruppe (bleibt, -RemoveCloudGroups)' }
            [PSCustomObject]@{ Aktion = $Act; Postfach = $G.Name; Adresse = $G.Address; Details = $G.Type }
        }
        foreach ($G in $Ad) {
            [PSCustomObject]@{ Aktion = 'AD-Gruppe (Skript, im lokalen AD entfernen)'; Postfach = $G.Name; Adresse = $G.Address; Details = $G.Type }
        }
    }
}

function Export-MailboxAccessReport {
    <#
    .SYNOPSIS
        Tenant-Gesamtreport aller Postfachrechte und Weiterleitungen als HTML und CSV.
    .EXAMPLE
        Export-MailboxAccessReport -Path C:\Temp\Report
    #>
    [CmdletBinding()]
    param(
        [string]$Path = (Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'MailboxAccess-Report')
    )
    Initialize-MailboxAccessSession -RequireCache
    $TR = Export-TenantReport -Folder $Path
    Write-Progress -Activity 'Tenant-Report' -Completed
    $TR
}

function New-MailboxAccessShortcut {
    <#
    .SYNOPSIS
        Legt eine Verknüpfung mit Icon an, die die Oberfläche ohne Konsolenfenster startet.
    .EXAMPLE
        New-MailboxAccessShortcut
        New-MailboxAccessShortcut -StartMenu
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [switch]$StartMenu,
        [string]$Path
    )
    if (-not $Path) {
        $Base = if ($StartMenu) { [Environment]::GetFolderPath('Programs') } else { [Environment]::GetFolderPath('Desktop') }
        $Path = Join-Path $Base 'MailboxAccess.lnk'
    }
    $Icon = Join-Path $PSScriptRoot 'mailbox.ico'
    if ($PSCmdlet.ShouldProcess($Path, 'Verknüpfung anlegen')) {
        $Shell = New-Object -ComObject WScript.Shell
        $Lnk   = $Shell.CreateShortcut($Path)
        $Lnk.TargetPath       = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
        $Lnk.Arguments        = '-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -Command "Import-Module MailboxAccess; Start-MailboxAccessGui"'
        $Lnk.WorkingDirectory = [Environment]::GetFolderPath('MyDocuments')
        $Lnk.WindowStyle      = 7   # minimiert - die Konsole blitzt nicht mehr sichtbar auf
        $Lnk.Description      = 'MailboxAccess - Exchange-Online-Postfachrechte'
        if (Test-Path $Icon) { $Lnk.IconLocation = "$Icon,0" }
        $Lnk.Save()
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Shell)
        Get-Item $Path
    }
}

#endregion
