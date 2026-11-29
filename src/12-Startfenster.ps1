#region ===== Startfenster + Exchange-Modul laden =====

# Das Laden von ExchangeOnlineManagement dauert je nach Rechner (Virenscanner, OneDrive-Ordner)
# 5-20 Sekunden. Damit der Start nicht "hängt", erscheint vorher ein kleines Startfenster
# in einem eigenen STA-Thread; es schließt sich, sobald das Hauptfenster angezeigt wird.

$script:SplashSync   = $null
$script:SplashPs     = $null
$script:SplashHandle = $null

$script:SplashScript = {
    Add-Type -AssemblyName System.Windows.Forms
    Add-Type -AssemblyName System.Drawing
    [System.Windows.Forms.Application]::EnableVisualStyles()

    $Sw = [System.Diagnostics.Stopwatch]::StartNew()

    $F = New-Object System.Windows.Forms.Form
    $F.Text            = 'MailboxAccess'
    $F.FormBorderStyle = 'FixedDialog'
    $F.ControlBox      = $false
    $F.MaximizeBox     = $false
    $F.MinimizeBox     = $false
    $F.StartPosition   = 'CenterScreen'
    $F.ShowInTaskbar   = $true
    $F.Font            = New-Object System.Drawing.Font('Segoe UI', 9)
    $F.ClientSize      = New-Object System.Drawing.Size(460, 116)
    if ($S.Icon) { try { $F.Icon = New-Object System.Drawing.Icon($S.Icon) } catch { } }

    $Title = New-Object System.Windows.Forms.Label
    $Title.Text = "Exchange Online - Postfachberechtigungen v$($S.Version)"
    $Title.Font = New-Object System.Drawing.Font('Segoe UI', 10, [System.Drawing.FontStyle]::Bold)
    $Title.SetBounds(16, 14, 428, 24)

    $Status = New-Object System.Windows.Forms.Label
    $Status.Text = $S.Text
    $Status.SetBounds(16, 44, 428, 22)

    $Bar = New-Object System.Windows.Forms.ProgressBar
    $Bar.Style = 'Marquee'
    $Bar.MarqueeAnimationSpeed = 30
    $Bar.SetBounds(16, 76, 428, 18)

    $F.Controls.AddRange([System.Windows.Forms.Control[]]@($Title, $Status, $Bar))

    $T = New-Object System.Windows.Forms.Timer
    $T.Interval = 250
    $T.Add_Tick({
        if ($S.Close) {
            $T.Stop()
            $F.Close()
        } else {
            $Status.Text = "$($S.Text)   ($([int]$Sw.Elapsed.TotalSeconds) s)"
        }
    })
    $F.Add_Shown({ $F.Activate(); $T.Start() })
    [void]$F.ShowDialog()
    $T.Dispose()
    $F.Dispose()
}

function Show-StartSplash {
    param([string]$Text = 'Starte...')
    if ($script:SplashSync) { return }
    try {
        $IconFile = $null
        $Dirs = @($PSScriptRoot)
        $Cp = Get-Variable -Name CachePath -ValueOnly -ErrorAction SilentlyContinue
        if ($Cp) { $Dirs += (Split-Path $Cp -Parent) }
        foreach ($D in $Dirs) {
            if ($D -and (Test-Path (Join-Path $D 'mailbox.ico'))) { $IconFile = Join-Path $D 'mailbox.ico'; break }
        }

        $script:SplashSync = [hashtable]::Synchronized(@{
            Text    = $Text
            Close   = $false
            Version = $script:AppVersion
            Icon    = $IconFile
        })

        $Rs = [runspacefactory]::CreateRunspace()
        $Rs.ApartmentState = 'STA'
        $Rs.ThreadOptions  = 'ReuseThread'
        $Rs.Open()
        $Rs.SessionStateProxy.SetVariable('S', $script:SplashSync)

        $script:SplashPs = [powershell]::Create()
        $script:SplashPs.Runspace = $Rs
        [void]$script:SplashPs.AddScript($script:SplashScript.ToString())
        $script:SplashHandle = $script:SplashPs.BeginInvoke()
    } catch {
        Write-DiagLog 'start_fehler.log' "Startfenster: $($_.Exception.Message)"
        $script:SplashSync = $null
    }
}

function Update-StartSplash {
    param([string]$Text)
    if ($script:SplashSync) { $script:SplashSync.Text = $Text }
}

function Close-StartSplash {
    if (-not $script:SplashSync) { return }
    $script:SplashSync.Close = $true
    try {
        if ($script:SplashHandle) {
            [void]$script:SplashHandle.AsyncWaitHandle.WaitOne(3000)
            if ($script:SplashHandle.IsCompleted) { [void]$script:SplashPs.EndInvoke($script:SplashHandle) }
        }
        if ($script:SplashPs) {
            $script:SplashPs.Runspace.Close()
            $script:SplashPs.Dispose()
        }
    } catch {
        Write-DiagLog 'start_fehler.log' "Startfenster schließen: $($_.Exception.Message)"
    }
    $script:SplashSync   = $null
    $script:SplashPs     = $null
    $script:SplashHandle = $null
}

function Initialize-ExoModule {
    # Lädt ExchangeOnlineManagement; fehlt es, wird (GUI) die Installation angeboten.
    # Rückgabe: $true = Modul geladen
    param([switch]$Gui)

    if (Get-Module ExchangeOnlineManagement) { return $true }

    $InstallCmd = 'Install-Module ExchangeOnlineManagement -Scope CurrentUser'
    if (-not (Get-Module ExchangeOnlineManagement -ListAvailable)) {
        if (-not $Gui) {
            Write-Error "Das PowerShell-Modul 'ExchangeOnlineManagement' ist nicht installiert. Installation: $InstallCmd"
            return $false
        }
        Add-Type -AssemblyName System.Windows.Forms
        $Ans = [System.Windows.Forms.MessageBox]::Show(
            ("Das PowerShell-Modul 'ExchangeOnlineManagement' wird benötigt und ist nicht installiert.`n`n" +
             "Jetzt für den aktuellen Benutzer installieren?`n`n$InstallCmd"),
            'MailboxAccess - Modul fehlt', 'YesNo', 'Question')
        if ($Ans -ne 'Yes') { return $false }

        Update-StartSplash 'Installiere ExchangeOnlineManagement aus der PowerShell Gallery...'
        try {
            if (-not (Get-PackageProvider -Name NuGet -ListAvailable -ErrorAction SilentlyContinue)) {
                Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force | Out-Null
            }
            Install-Module ExchangeOnlineManagement -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
        } catch {
            Write-DiagLog 'start_fehler.log' "Installation ExchangeOnlineManagement: $($_.Exception.Message)"
            [void][System.Windows.Forms.MessageBox]::Show(
                "Installation fehlgeschlagen:`n$($_.Exception.Message)`n`nManuell installieren:`n$InstallCmd",
                'MailboxAccess', 'OK', 'Error')
            return $false
        }
    }

    Update-StartSplash 'Lade Exchange-Online-Modul (kann einige Sekunden dauern)...'
    Import-Module ExchangeOnlineManagement -Global -ErrorAction Stop
    return $true
}

#endregion

