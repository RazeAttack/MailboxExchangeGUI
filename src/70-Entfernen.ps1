#region ===== Berechtigungen entfernen =====

function Remove-UserMailboxAccess {
    <#
        Entfernt direkte Berechtigungen eines Benutzers.
        Items: @{ Adresse; Postfach; Perms = @('FullAccess','SendAs','SendOnBehalf','Kalender','Buchungsstellvertreter') }
        Jede Aktion wird in %LOCALAPPDATA%\EXOMailboxAccess\aenderungen.log protokolliert.
    #>
    param(
        [Parameter(Mandatory)][string]$User,
        [Parameter(Mandatory)][object[]]$Items,
        [string]$Admin,
        [scriptblock]$OnProgress = $script:DefaultProgress
    )

    $LogDir  = Split-Path $CachePath -Parent
    $LogFile = Join-Path $LogDir 'aenderungen.log'
    if (-not (Test-Path $LogDir)) { New-Item -ItemType Directory -Path $LogDir -Force | Out-Null }

    # Benutzer auflösen (UPN als Trustee, Schlüssel für die Cache-Bereinigung)
    & $OnProgress 'Entfernen' 'Benutzer auflösen...' -1
    $R    = Get-EXORecipient -Identity $User -Properties Alias, DisplayName, Name, DistinguishedName, ExternalDirectoryObjectId
    $Keys = New-KeySet @($R.PrimarySmtpAddress, $R.Name, $R.Alias, $R.DisplayName, $R.Identity, $R.ExternalDirectoryObjectId, $R.DistinguishedName, $User)
    $Upn  = $null
    try {
        $Upn = (Get-EXOMailbox -Identity $User -Properties UserPrincipalName -ErrorAction Stop).UserPrincipalName
        if ($Upn) { [void]$Keys.Add($Upn) }
    } catch { }
    $Trustee = if ($Upn) { [string]$Upn } else { [string]$R.PrimarySmtpAddress }

    $Total  = [Math]::Max([int](@($Items | ForEach-Object { @($_.Perms).Count }) | Measure-Object -Sum).Sum, 1)
    $Done   = 0
    $Report = [System.Collections.Generic.List[object]]::new()

    foreach ($It in $Items) {
        foreach ($P in @($It.Perms)) {
            $Done++
            & $OnProgress 'Entfernen' "$P - $($It.Adresse)" ([int]($Done / $Total * 100))

            $Ok  = $true
            $Msg = 'entfernt'
            try {
                switch ($P) {
                    'FullAccess' {
                        Remove-MailboxPermission -Identity $It.Adresse -User $Trustee -AccessRights FullAccess `
                            -InheritanceType All -Confirm:$false -ErrorAction Stop | Out-Null
                    }
                    'SendAs' {
                        Remove-RecipientPermission -Identity $It.Adresse -Trustee $Trustee -AccessRights SendAs `
                            -Confirm:$false -ErrorAction Stop | Out-Null
                    }
                    'SendOnBehalf' {
                        Set-Mailbox -Identity $It.Adresse -GrantSendOnBehalfTo @{ Remove = $Trustee } `
                            -Confirm:$false -ErrorAction Stop | Out-Null
                    }
                    'Kalender' {
                        $Folder = Get-CalendarFolderId -Address $It.Adresse
                        Remove-MailboxFolderPermission -Identity $Folder -User $Trustee -Confirm:$false -ErrorAction Stop | Out-Null
                    }
                    'Buchungsstellvertreter' {
                        $CP   = Get-CalendarProcessing -Identity $It.Adresse -ErrorAction Stop
                        $All  = @($CP.ResourceDelegates | Where-Object { $_ })
                        $Keep = @($All | Where-Object {
                            $N  = [string]$_
                            $Nm = if ($_.PSObject.Properties['Name']) { [string]$_.Name } else { $N }
                            $Dn = if ($_.PSObject.Properties['DistinguishedName']) { [string]$_.DistinguishedName } else { '' }
                            -not ($Keys.Contains($N) -or $Keys.Contains($Nm) -or ($Dn -and $Keys.Contains($Dn)))
                        })
                        if ($Keep.Count -eq $All.Count) { throw 'Benutzer ist kein Buchungsstellvertreter (mehr)' }
                        $New = @($Keep | ForEach-Object {
                            if ($_.PSObject.Properties['DistinguishedName'] -and $_.DistinguishedName) { [string]$_.DistinguishedName } else { [string]$_ }
                        })
                        if ($New.Count -eq 0) { $New = $null }
                        Set-CalendarProcessing -Identity $It.Adresse -ResourceDelegates $New -Confirm:$false -ErrorAction Stop | Out-Null
                    }
                    default { throw "Unbekannte Berechtigung '$P'" }
                }
            } catch {
                $Ok  = $false
                $Msg = $_.Exception.Message
            }

            $Report.Add([PSCustomObject]@{
                Postfach     = $It.Postfach
                Adresse      = $It.Adresse
                Berechtigung = $P
                Ok           = $Ok
                Meldung      = $Msg
            })

            # Protokoll
            $LogState = if ($Ok) { 'OK' } else { 'FEHLER' }
            $Line     = '{0:yyyy-MM-dd HH:mm:ss};{1};{2};{3};{4};{5};{6}' -f (Get-Date), $Admin, $User, $It.Adresse, $P, $LogState, ($Msg -replace '[\r\n;]', ' ')
            Add-Content -Path $LogFile -Value $Line -Encoding UTF8

            # Cache bereinigen - sonst taucht das Recht bei der nächsten Abfrage wieder auf
            if ($Ok -and $script:Cache) {
                switch ($P) {
                    'FullAccess' {
                        $script:Cache.FullAccess = @($script:Cache.FullAccess | Where-Object {
                            -not ($_.Mailbox -eq $It.Adresse -and $Keys.Contains([string]$_.Trustee) -and -not $_.Inherited)
                        })
                    }
                    'Kalender' {
                        $script:Cache.Calendar = @($script:Cache.Calendar | Where-Object {
                            -not ($_.Mailbox -eq $It.Adresse -and ($Keys.Contains([string]$_.TrusteeSmtp) -or $Keys.Contains([string]$_.TrusteeName)))
                        })
                    }
                    'Buchungsstellvertreter' {
                        $script:Cache.RoomDelegates = @($script:Cache.RoomDelegates | Where-Object {
                            $_ -and -not ($_.Mailbox -eq $It.Adresse -and ($Keys.Contains([string]$_.Delegate) -or ($_.DelegateDn -and $Keys.Contains([string]$_.DelegateDn))))
                        })
                    }
                }
            }
        }
    }

    if ($script:Cache) { Save-AccessCache }
    return $Report
}

function ConvertTo-RemoveItems {
    # Direkte, entfernbare Rechte aus Abfrageergebnissen -> Items für Remove-UserMailboxAccess
    param([object[]]$Entries)
    $Removable = @('FullAccess', 'SendAs', 'SendOnBehalf', 'Kalender', 'Buchungsstellvertreter')
    $Direct = @($Entries | Where-Object { $_ -and $_.Quelle -eq 'direkt' -and $_.Adresse -and $Removable -contains [string]$_.Berechtigung })
    return @($Direct | Group-Object { [string]$_.Adresse } | ForEach-Object {
        [PSCustomObject]@{
            Adresse  = [string]$_.Group[0].Adresse
            Postfach = [string]$_.Group[0].Postfach
            Perms    = @($_.Group | ForEach-Object { [string]$_.Berechtigung } | Select-Object -Unique)
        }
    })
}

function New-AdGroupRemovalScript {
    <#
        Erzeugt ein Skript mit Remove-ADGroupMember-Befehlen für Gruppen, die aus dem lokalen AD
        synchronisiert werden (in Exchange Online schreibgeschützt).
    #>
    param(
        [Parameter(Mandatory)]$UserInfo,
        [Parameter(Mandatory)][object[]]$Groups,
        [Parameter(Mandatory)][string]$Path
    )
    $Id = if ($UserInfo.Upn) { [string]$UserInfo.Upn } else { [string]$UserInfo.Smtp }
    $Id = $Id -replace "'", "''"
    $Lines = [System.Collections.Generic.List[string]]::new()
    $Lines.Add("# Offboarding: $($UserInfo.Name) ($Id)")
    $Lines.Add("# Erzeugt von MailboxAccess am $((Get-Date).ToString('dd.MM.yyyy HH:mm'))")
    $Lines.Add('#')
    $Lines.Add('# Diese Gruppen werden aus dem lokalen Active Directory synchronisiert (Entra Connect)')
    $Lines.Add('# und lassen sich in Exchange Online nicht ändern. Ausführen auf einem DC oder einem')
    $Lines.Add('# Rechner mit RSAT (Modul ActiveDirectory). Danach den nächsten Sync abwarten.')
    $Lines.Add('#Requires -Modules ActiveDirectory')
    $Lines.Add('')
    $Lines.Add("`$UserId = '$Id'")
    $Lines.Add('$Groups = @(')
    foreach ($G in $Groups) {
        $Key  = if ($G.Address) { [string]$G.Address } else { [string]$G.Name }
        $Line = "    '{0}'   # {1}" -f ($Key -replace "'", "''"), $G.Name
        $Lines.Add($Line)
    }
    $Lines.Add(')')
    $Lines.Add('')
    $Lines.Add('$AdUser = Get-ADUser -Filter "UserPrincipalName -eq ''$UserId'' -or mail -eq ''$UserId''" -ErrorAction Stop')
    $Lines.Add('if (-not $AdUser) { throw "Benutzer nicht im AD gefunden: $UserId" }')
    $Lines.Add('foreach ($Key in $Groups) {')
    $Lines.Add('    $G = Get-ADGroup -Filter "mail -eq ''$Key'' -or Name -eq ''$Key''" -ErrorAction SilentlyContinue | Select-Object -First 1')
    $Lines.Add('    if (-not $G) { Write-Warning "Gruppe nicht gefunden: $Key"; continue }')
    $Lines.Add('    Remove-ADGroupMember -Identity $G -Members $AdUser -Confirm:$false')
    $Lines.Add('    Write-Host "Entfernt aus: $($G.Name)" -ForegroundColor Green')
    $Lines.Add('}')
    $Lines.Add('')
    $Lines.Add('# Optional: Synchronisation sofort anstoßen (auf dem Entra-Connect-Server):')
    $Lines.Add('# Start-ADSyncSyncCycle -PolicyType Delta')

    $Dir = Split-Path $Path -Parent
    if (-not (Test-Path $Dir)) { New-Item -ItemType Directory -Path $Dir -Force | Out-Null }
    [System.IO.File]::WriteAllText($Path, ($Lines -join "`r`n") + "`r`n", (New-Object System.Text.UTF8Encoding $true))
    return $Path
}

function Invoke-Offboarding {
    <#
        Offboarding eines Benutzers:
        1. Live-Prüfung (betroffene Postfächer oder vollständiger Abgleich)
        2. Nachweis-CSV mit dem geprüften Stand
        3. Alle direkten Rechte entfernen
        4. Optional Mitgliedschaften in Cloud-Gruppen entfernen;
           für AD-synchronisierte Gruppen ein Skript mit Remove-ADGroupMember erzeugen
        5. Verbleibenden Zugriff ermitteln
    #>
    param(
        [Parameter(Mandatory)][string]$User,
        [switch]$FullCheck,
        [switch]$RemoveCloudGroups,
        [string]$Folder,
        [string]$Admin,
        [scriptblock]$OnProgress = $script:DefaultProgress
    )
    if (-not $script:Cache) { throw 'Kein Cache vorhanden. Bitte zuerst den Cache aufbauen.' }
    $Log = [System.Collections.Generic.List[string]]::new()

    # 1. Live-Prüfung
    if ($FullCheck) {
        Build-AccessCache -IncludeCalendar:([bool]$script:Cache.HasCalendar) -OnProgress $OnProgress
        $Log.Add('Live-Prüfung: vollständiger Abgleich aller Postfächer durchgeführt')
        $Pre = @(Find-UserMailboxAccess -User $User -OnProgress $OnProgress)
    } else {
        $Pre   = @(Find-UserMailboxAccess -User $User -OnProgress $OnProgress)
        $Addrs = @($Pre | Where-Object { $_ -and $_.Adresse } | ForEach-Object { [string]$_.Adresse } | Select-Object -Unique)
        if ($Addrs.Count) {
            $Live = Update-CacheLive -Addresses $Addrs -OnProgress $OnProgress
            $Pre  = @(Find-UserMailboxAccess -User $User -OnProgress $OnProgress)
            $Log.Add("Live-Prüfung: $($Live.Checked) betroffene Postfächer neu gelesen")
        }
        $Log.Add("Letzter Vollabgleich: $(([datetime]$script:Cache.Created).ToString('dd.MM.yyyy HH:mm')) (SendAs/SendOnBehalf immer live)")
    }
    $Groups   = @($script:LastGroupInfo | Where-Object { $_ })
    $UserInfo = $script:LastUserInfo

    # 2. Nachweis-CSV (geprüfter Stand, vor dem Entfernen)
    if (-not $Folder) { $Folder = Join-Path (Split-Path $CachePath -Parent) 'Offboarding' }
    if (-not (Test-Path $Folder)) { New-Item -ItemType Directory -Path $Folder -Force | Out-Null }
    $Stamp = '{0}_{1:yyyyMMdd_HHmm}' -f (($User -split '@')[0]), (Get-Date)
    $Csv   = Join-Path $Folder ("Offboarding_{0}_live.csv" -f $Stamp)
    $Pre | Select-Object Postfach, Adresse, Typ, Berechtigung, Rechte, Quelle |
        Export-Csv -Path $Csv -NoTypeInformation -Encoding UTF8 -Delimiter ';'

    # 3. Direkte Rechte entfernen
    $Items = @(ConvertTo-RemoveItems -Entries $Pre)
    $Rep   = @()
    if ($Items.Count) {
        $Rep = @(Remove-UserMailboxAccess -User $User -Items $Items -Admin $Admin -OnProgress $OnProgress)
    }

    # 4. Gruppen (nur direkte Mitgliedschaften - verschachtelte entfallen damit automatisch)
    $Direct      = @($Groups | Where-Object { $_.Depth -eq 1 })
    $AdGroups    = @($Direct | Where-Object { $_.IsDirSynced })
    $CloudGroups = @($Direct | Where-Object { -not $_.IsDirSynced -and $_.Type -ne 'DynamicDistributionGroup' })
    $GrpRep = @()
    if ($RemoveCloudGroups -and $CloudGroups.Count) {
        $GItems = @($CloudGroups | ForEach-Object { ConvertTo-GroupItem $_.Group })
        $GrpRep = @(Set-GroupMembership -User $User -Remove $GItems -Admin $Admin -OnProgress $OnProgress)
    }
    $AdScript = $null
    if ($AdGroups.Count -and $UserInfo) {
        $AdScript = New-AdGroupRemovalScript -UserInfo $UserInfo -Groups $AdGroups -Path (Join-Path $Folder ("Offboarding_{0}_AD-Gruppen.ps1" -f $Stamp))
    }

    # 5. Verbleibender Zugriff
    & $OnProgress 'Offboarding' 'Verbleibenden Zugriff prüfen...' -1
    $Post = @(Find-UserMailboxAccess -User $User -OnProgress $OnProgress)
    if ($Items.Count) { $Post = @(Merge-ChangeIntoResults -Results $Post -Report $Rep -Mode 'Remove' -Items $Items) }

    return [PSCustomObject]@{
        User        = $User
        Log         = $Log.ToArray()
        Csv         = $Csv
        Items       = $Items
        Report      = $Rep
        GroupReport = $GrpRep
        CloudGroups = $CloudGroups
        AdGroups    = $AdGroups
        AdScript    = $AdScript
        Remaining   = $Post
    }
}

function Format-OffboardReport($O) {
    $Ok   = @($O.Report | Where-Object { $_.Ok }).Count
    $Fail = @($O.Report).Count - $Ok
    $T = [System.Collections.Generic.List[string]]::new()
    $T.Add("Offboarding: $($O.User)")
    foreach ($L in $O.Log) { $T.Add($L) }
    $T.Add('')
    $T.Add("Direkte Rechte entfernt: $Ok   Fehler: $Fail")
    foreach ($E in $O.Report) {
        if ($E.Ok) { $T.Add("  OK       $($E.Postfach) - $($E.Berechtigung)") }
        else       { $T.Add("  FEHLER   $($E.Postfach) - $($E.Berechtigung): $($E.Meldung)") }
    }
    if (@($O.CloudGroups).Count) {
        $T.Add('')
        if (@($O.GroupReport).Count) {
            $T.Add('Cloud-Gruppen:')
            foreach ($G in $O.GroupReport) {
                if ($G.Ok) { $T.Add("  OK       $($G.Gruppe) - entfernt") } else { $T.Add("  FEHLER   $($G.Gruppe): $($G.Meldung)") }
            }
        } else {
            $T.Add("Cloud-Gruppen (nicht geändert): $((@($O.CloudGroups) | ForEach-Object { $_.Name }) -join ', ')")
        }
    }
    if (@($O.AdGroups).Count) {
        $T.Add('')
        $T.Add('AD-Gruppen (in Exchange Online schreibgeschützt, im lokalen AD entfernen):')
        foreach ($G in $O.AdGroups) { $T.Add("  $($G.Name)") }
        $T.Add("  Skript: $($O.AdScript)")
    }
    $Rest = @($O.Remaining | Where-Object { $_ })
    $T.Add('')
    $T.Add("Verbleibender Zugriff: $($Rest.Count)")
    foreach ($E in ($Rest | Select-Object -First 40)) { $T.Add("  $($E.Berechtigung)  $($E.Postfach)  [$($E.Quelle)]") }
    if ($Rest.Count -gt 40) { $T.Add("  ... und $($Rest.Count - 40) weitere") }
    $T.Add('')
    $T.Add('Hinweis: Gruppenänderungen wirken erst nach der Replikation (einige Minuten), AD-Gruppen erst nach Ausführen des Skripts und dem nächsten Entra-Connect-Sync.')
    $T.Add("Nachweis: $($O.Csv)")
    return ($T -join "`n")
}

#endregion
