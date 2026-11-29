<#
.SYNOPSIS
    Installiert MailboxAccess: baut MailboxAccess.exe aus dem Quellcode und legt Verknüpfungen an.

.DESCRIPTION
    Grafischer Installer für den Quellcode-Ordner (Repo / Download-ZIP).

    Ablauf:
      1. Installationsordner wählen   (Standard: %LOCALAPPDATA%\Programs\MailboxAccess - keine Adminrechte nötig)
      2. Verknüpfungen wählen         (Desktop, Startmenü, beliebiger weiterer Ordner)
      3. MailboxAccess.exe wird mit Build-MailboxAccessExe.ps1 gebaut (ps2exe wird bei Bedarf installiert)
      4. EXE, Icon und Setup werden in den Installationsordner kopiert, Verknüpfungen angelegt
      5. Eintrag unter "Apps & Features" (Deinstallation über Windows oder Setup-MailboxAccess.ps1 -Uninstall)

    Start: Rechtsklick auf Setup-MailboxAccess.ps1 -> "Mit PowerShell ausführen"

.EXAMPLE
    .\Setup-MailboxAccess.ps1

.EXAMPLE
    .\Setup-MailboxAccess.ps1 -Uninstall
#>
[CmdletBinding()]
param(
    [switch]$Uninstall
)

$ErrorActionPreference = 'Stop'

$RegKey     = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\MailboxAccess'
$DefaultDir = Join-Path $env:LOCALAPPDATA 'Programs\MailboxAccess'
$DataDir    = Join-Path $env:LOCALAPPDATA 'EXOMailboxAccess'
$OwnFiles   = @('MailboxAccess.exe', 'mailbox.ico', 'Setup-MailboxAccess.ps1', 'verknuepfungen.txt')
$SrcRoot    = $PSScriptRoot
$BuildExe   = Join-Path $SrcRoot 'Build-MailboxAccessExe.ps1'
$HasSources = (Test-Path $BuildExe) -and (Test-Path (Join-Path $SrcRoot 'Get-UserMailboxAccess.ps1'))

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

# Konsolenfenster während des Setups ausblenden (wird am Ende wieder eingeblendet)
$ConsoleHwnd = [IntPtr]::Zero
try {
    if (-not ('SetupMbx.Win' -as [type])) {
        Add-Type -Namespace SetupMbx -Name Win -MemberDefinition @'
[DllImport("kernel32.dll")] public static extern IntPtr GetConsoleWindow();
[DllImport("user32.dll")]   public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);
[DllImport("user32.dll")]   public static extern bool IsWindowVisible(IntPtr hWnd);
'@
    }
    $ConsoleHwnd = [SetupMbx.Win]::GetConsoleWindow()
    # Über Setup.cmd gestartet (-WindowStyle Hidden) ist die Konsole schon unsichtbar - dann am Ende nicht einblenden
    if ($ConsoleHwnd -ne [IntPtr]::Zero -and -not [SetupMbx.Win]::IsWindowVisible($ConsoleHwnd)) { $ConsoleHwnd = [IntPtr]::Zero }
    if ($ConsoleHwnd -ne [IntPtr]::Zero) { [void][SetupMbx.Win]::ShowWindow($ConsoleHwnd, 0) }
} catch { }

function Show-Console {
    if ($script:ConsoleHwnd -ne [IntPtr]::Zero) { try { [void][SetupMbx.Win]::ShowWindow($script:ConsoleHwnd, 5) } catch { } }
}

function Show-Msg {
    param([string]$Text, [string]$Buttons = 'OK', [string]$Icon = 'Information', $Owner)
    if ($Owner) { return [System.Windows.Forms.MessageBox]::Show($Owner, $Text, 'MailboxAccess Setup', $Buttons, $Icon) }
    return [System.Windows.Forms.MessageBox]::Show($Text, 'MailboxAccess Setup', $Buttons, $Icon)
}

function Get-SourceVersion {
    $File = Join-Path $SrcRoot 'src\00-Header.ps1'
    if (-not (Test-Path $File)) { $File = Join-Path $SrcRoot 'Get-UserMailboxAccess.ps1' }
    if (-not (Test-Path $File)) { return '' }
    $M = [regex]::Match([System.IO.File]::ReadAllText($File), "\`$script:AppVersion\s*=\s*'([0-9.]+)'")
    if ($M.Success) { return $M.Groups[1].Value }
    return ''
}

function Get-InstallInfo {
    return (Get-ItemProperty -Path $RegKey -ErrorAction SilentlyContinue)
}

#region ---------------------------------------------------------------- Deinstallation

function Invoke-Uninstall {
    param($Owner)
    $Info = Get-InstallInfo
    if (-not $Info) {
        [void](Show-Msg 'MailboxAccess ist nicht installiert.' -Owner $Owner)
        return $false
    }
    $Dir = [string]$Info.InstallLocation
    $Ans = Show-Msg "MailboxAccess $($Info.DisplayVersion) deinstallieren?`n`nProgrammordner:`n$Dir" 'YesNo' 'Question' $Owner
    if ($Ans -ne 'Yes') { return $false }

    # Verknüpfungen entfernen
    $ListFile = Join-Path $Dir 'verknuepfungen.txt'
    if (Test-Path $ListFile) {
        foreach ($L in (Get-Content -Path $ListFile -Encoding UTF8)) {
            if ($L -and $L.EndsWith('.lnk') -and (Test-Path -LiteralPath $L)) { Remove-Item -LiteralPath $L -Force -ErrorAction SilentlyContinue }
        }
    }

    # Nur eigene Dateien löschen, Ordner nur wenn danach leer (Schutz vor falsch gewähltem Ordner)
    foreach ($F in $OwnFiles) {
        $P = Join-Path $Dir $F
        if (Test-Path -LiteralPath $P) { Remove-Item -LiteralPath $P -Force -ErrorAction SilentlyContinue }
    }
    if ((Test-Path -LiteralPath $Dir) -and -not (Get-ChildItem -LiteralPath $Dir -Force)) {
        Remove-Item -LiteralPath $Dir -Force -ErrorAction SilentlyContinue
    }
    Remove-Item -Path $RegKey -Force -ErrorAction SilentlyContinue

    if (Test-Path $DataDir) {
        $Ans = Show-Msg "Auch Cache, Protokolle und Einstellungen löschen?`n`n$DataDir`n`n(Nein = beim nächsten Installieren weiterverwenden)" 'YesNo' 'Question' $Owner
        if ($Ans -eq 'Yes') { Remove-Item -Path $DataDir -Recurse -Force -ErrorAction SilentlyContinue }
    }
    [void](Show-Msg 'MailboxAccess wurde deinstalliert.' -Owner $Owner)
    return $true
}

#endregion

#region ---------------------------------------------------------------- Installation

function New-AppShortcut {
    param([string]$LnkPath, [string]$ExePath, [string]$WorkDir, [string]$Version)
    $Shell = New-Object -ComObject WScript.Shell
    try {
        $Lnk = $Shell.CreateShortcut($LnkPath)
        $Lnk.TargetPath       = $ExePath
        $Lnk.WorkingDirectory = $WorkDir
        $Lnk.IconLocation     = "$ExePath,0"
        $Lnk.Description      = "MailboxAccess $Version - Exchange-Online-Postfachrechte"
        $Lnk.Save()
    } finally {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Shell)
    }
}

function Invoke-ExeBuild {
    # Baut die EXE in einem eigenen, unsichtbaren PowerShell-Prozess; die Oberfläche bleibt bedienbar
    param([string]$TargetExe, [scriptblock]$OnTick)

    $LogFile = Join-Path $env:TEMP "MailboxAccess-Setup-$PID.log"
    $Ico     = Join-Path $SrcRoot 'mailbox.ico'
    $Q = { param($s) $s -replace "'", "''" }

    $Cmd = @"
`$ErrorActionPreference = 'Stop'
& {
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        if (-not (Get-Module ps2exe -ListAvailable)) {
            Write-Output 'Installiere ps2exe (einmalig)...'
            if (-not (Get-PackageProvider -Name NuGet -ListAvailable -ErrorAction SilentlyContinue)) {
                Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force | Out-Null
            }
            Install-Module ps2exe -Scope CurrentUser -Force
        }
        Set-Location -LiteralPath '$(& $Q $SrcRoot)'
        & '$(& $Q $BuildExe)' -OutputFile '$(& $Q $TargetExe)' -IconFile '$(& $Q $Ico)'
    } catch {
        Write-Output ('FEHLER: ' + `$_.Exception.Message)
    }
} *>&1 | Out-File -FilePath '$(& $Q $LogFile)' -Encoding UTF8
"@
    $Enc = [Convert]::ToBase64String([System.Text.Encoding]::Unicode.GetBytes($Cmd))

    $Psi = New-Object System.Diagnostics.ProcessStartInfo
    $Psi.FileName        = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $Psi.Arguments       = "-NoProfile -ExecutionPolicy Bypass -EncodedCommand $Enc"
    $Psi.UseShellExecute = $false
    $Psi.CreateNoWindow  = $true
    $Proc = [System.Diagnostics.Process]::Start($Psi)

    $Sw = [System.Diagnostics.Stopwatch]::StartNew()
    while (-not $Proc.HasExited) {
        if ($OnTick) { & $OnTick ([int]$Sw.Elapsed.TotalSeconds) }
        [System.Windows.Forms.Application]::DoEvents()
        Start-Sleep -Milliseconds 100
    }

    $Log = if (Test-Path $LogFile) { (Get-Content -Path $LogFile -Encoding UTF8) -join "`r`n" } else { '' }
    Remove-Item -Path $LogFile -Force -ErrorAction SilentlyContinue
    return [PSCustomObject]@{ Ok = (Test-Path -LiteralPath $TargetExe); Log = $Log }
}

#endregion

#region ---------------------------------------------------------------- Ohne Quellcode / -Uninstall

try {
    if ($Uninstall) {
        [void](Invoke-Uninstall)
        return
    }
    if (-not $HasSources) {
        if (Get-InstallInfo) {
            [void](Invoke-Uninstall)
        } else {
            [void](Show-Msg ("Im Ordner des Setups fehlt der Quellcode (Build-MailboxAccessExe.ps1, Get-UserMailboxAccess.ps1).`n`n" +
                             "Setup-MailboxAccess.ps1 bitte aus dem entpackten Repo-Ordner starten.") 'OK' 'Error')
        }
        return
    }
} finally {
    if ($Uninstall -or -not $HasSources) { Show-Console }
}

#endregion

#region ---------------------------------------------------------------- Oberfläche

$Version = Get-SourceVersion
$Existing = Get-InstallInfo
$IconFile = Join-Path $SrcRoot 'mailbox.ico'

$Form = New-Object System.Windows.Forms.Form
$Form.Text            = "MailboxAccess $Version - Setup"
$Form.FormBorderStyle = 'FixedDialog'
$Form.MaximizeBox     = $false
$Form.StartPosition   = 'CenterScreen'
$Form.Font            = New-Object System.Drawing.Font('Segoe UI', 9)
$Form.ClientSize      = New-Object System.Drawing.Size(600, 500)
if (Test-Path $IconFile) { try { $Form.Icon = New-Object System.Drawing.Icon($IconFile) } catch { } }

$LblTitle = New-Object System.Windows.Forms.Label
$LblTitle.Text = "MailboxAccess $Version installieren"
$LblTitle.Font = New-Object System.Drawing.Font('Segoe UI', 12, [System.Drawing.FontStyle]::Bold)
$LblTitle.SetBounds(16, 12, 568, 26)

$LblSub = New-Object System.Windows.Forms.Label
$LblSub.Text = if ($Existing) {
    "Installiert ist Version $($Existing.DisplayVersion) - sie wird ersetzt. Cache und Einstellungen bleiben erhalten."
} else {
    'Baut MailboxAccess.exe aus diesem Ordner und legt Verknüpfungen mit Icon an. Keine Adminrechte nötig.'
}
$LblSub.SetBounds(16, 40, 568, 20)
$LblSub.ForeColor = [System.Drawing.SystemColors]::GrayText

# Installationsordner
$GrpDir = New-Object System.Windows.Forms.GroupBox
$GrpDir.Text = 'Installationsordner'
$GrpDir.SetBounds(16, 70, 568, 62)

$TxtDir = New-Object System.Windows.Forms.TextBox
$TxtDir.SetBounds(12, 24, 430, 23)
$TxtDir.Text = if ($Existing -and $Existing.InstallLocation) { [string]$Existing.InstallLocation } else { $DefaultDir }

$BtnDir = New-Object System.Windows.Forms.Button
$BtnDir.Text = 'Durchsuchen...'
$BtnDir.SetBounds(450, 23, 106, 26)
$GrpDir.Controls.AddRange([System.Windows.Forms.Control[]]@($TxtDir, $BtnDir))

# Verknüpfungen
$GrpLnk = New-Object System.Windows.Forms.GroupBox
$GrpLnk.Text = 'Verknüpfungen anlegen'
$GrpLnk.SetBounds(16, 142, 568, 118)

$ChkDesktop = New-Object System.Windows.Forms.CheckBox
$ChkDesktop.Text = 'Desktop'
$ChkDesktop.Checked = $true
$ChkDesktop.SetBounds(12, 24, 200, 22)

$ChkStart = New-Object System.Windows.Forms.CheckBox
$ChkStart.Text = 'Startmenü'
$ChkStart.Checked = $true
$ChkStart.SetBounds(12, 50, 200, 22)

$ChkCustom = New-Object System.Windows.Forms.CheckBox
$ChkCustom.Text = 'Weiterer Ordner:'
$ChkCustom.SetBounds(12, 80, 120, 22)

$TxtCustom = New-Object System.Windows.Forms.TextBox
$TxtCustom.SetBounds(136, 80, 306, 23)
$TxtCustom.Enabled = $false

$BtnCustom = New-Object System.Windows.Forms.Button
$BtnCustom.Text = 'Durchsuchen...'
$BtnCustom.SetBounds(450, 79, 106, 26)
$BtnCustom.Enabled = $false
$GrpLnk.Controls.AddRange([System.Windows.Forms.Control[]]@($ChkDesktop, $ChkStart, $ChkCustom, $TxtCustom, $BtnCustom))

# Protokoll + Fortschritt
$TxtLog = New-Object System.Windows.Forms.TextBox
$TxtLog.Multiline  = $true
$TxtLog.ReadOnly   = $true
$TxtLog.ScrollBars = 'Vertical'
$TxtLog.Font       = New-Object System.Drawing.Font('Consolas', 9)
$TxtLog.SetBounds(16, 272, 568, 150)
$TxtLog.BackColor  = [System.Drawing.SystemColors]::Window

$Bar = New-Object System.Windows.Forms.ProgressBar
$Bar.SetBounds(16, 430, 568, 14)
$Bar.Style = 'Continuous'

# Schaltflächen
$BtnUninstall = New-Object System.Windows.Forms.Button
$BtnUninstall.Text = 'Deinstallieren'
$BtnUninstall.SetBounds(16, 456, 120, 30)
$BtnUninstall.Visible = [bool]$Existing

$BtnInstall = New-Object System.Windows.Forms.Button
$BtnInstall.Text = if ($Existing) { 'Aktualisieren' } else { 'Installieren' }
$BtnInstall.SetBounds(358, 456, 110, 30)

$BtnCancel = New-Object System.Windows.Forms.Button
$BtnCancel.Text = 'Abbrechen'
$BtnCancel.SetBounds(474, 456, 110, 30)

$Form.Controls.AddRange([System.Windows.Forms.Control[]]@($LblTitle, $LblSub, $GrpDir, $GrpLnk, $TxtLog, $Bar, $BtnUninstall, $BtnInstall, $BtnCancel))
$Form.AcceptButton = $BtnInstall
$Form.CancelButton = $BtnCancel

function Write-SetupLog([string]$Text) {
    $TxtLog.AppendText($Text + "`r`n")
    [System.Windows.Forms.Application]::DoEvents()
}

function Select-Folder([string]$Start, [string]$Description) {
    $Dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $Dlg.Description         = $Description
    $Dlg.ShowNewFolderButton = $true
    if ($Start -and (Test-Path -LiteralPath $Start)) { $Dlg.SelectedPath = $Start }
    $Res = $Dlg.ShowDialog($Form)
    $Sel = $Dlg.SelectedPath
    $Dlg.Dispose()
    if ($Res -eq 'OK') { return $Sel }
    return $null
}

$BtnDir.Add_Click({
    $Start = if (Test-Path -LiteralPath $TxtDir.Text) { $TxtDir.Text } else { Split-Path $TxtDir.Text -Parent }
    $Sel = Select-Folder $Start 'Installationsordner für MailboxAccess wählen'
    if ($Sel) {
        # Eigenen Unterordner anlegen, wenn ein allgemeiner Ordner gewählt wurde
        if ((Split-Path $Sel -Leaf) -ne 'MailboxAccess') { $Sel = Join-Path $Sel 'MailboxAccess' }
        $TxtDir.Text = $Sel
    }
})

$ChkCustom.Add_CheckedChanged({
    $TxtCustom.Enabled = $ChkCustom.Checked
    $BtnCustom.Enabled = $ChkCustom.Checked
    if ($ChkCustom.Checked -and -not $TxtCustom.Text) { $BtnCustom.PerformClick() }
})

$BtnCustom.Add_Click({
    $Sel = Select-Folder $TxtCustom.Text 'Ordner für die Verknüpfung wählen'
    if ($Sel) { $TxtCustom.Text = $Sel }
})

$BtnCancel.Add_Click({ $Form.Close() })

$BtnUninstall.Add_Click({
    if (Invoke-Uninstall -Owner $Form) { $Form.Close() }
})

$BtnInstall.Add_Click({
    $Dir = $TxtDir.Text.Trim()
    if (-not $Dir) { [void](Show-Msg 'Bitte einen Installationsordner angeben.' 'OK' 'Warning' $Form); return }
    if ($ChkCustom.Checked -and -not (Test-Path -LiteralPath $TxtCustom.Text)) {
        [void](Show-Msg 'Der weitere Ordner für die Verknüpfung existiert nicht.' 'OK' 'Warning' $Form); return
    }

    foreach ($C in @($BtnInstall, $BtnCancel, $BtnUninstall, $GrpDir, $GrpLnk)) { $C.Enabled = $false }
    $Form.UseWaitCursor = $true
    $TxtLog.Clear()
    $Ok = $false
    try {
        # 1. Ordner
        Write-SetupLog "Installationsordner: $Dir"
        if (-not (Test-Path -LiteralPath $Dir)) { New-Item -ItemType Directory -Path $Dir -Force | Out-Null }
        $Bar.Value = 10

        # 2. EXE bauen
        Write-SetupLog 'Baue MailboxAccess.exe (beim ersten Mal inkl. ps2exe, ca. 30-90 s)...'
        $TmpDir = Join-Path $env:TEMP "MailboxAccess-Build-$PID"
        if (Test-Path $TmpDir) { Remove-Item $TmpDir -Recurse -Force }
        New-Item -ItemType Directory -Path $TmpDir -Force | Out-Null
        $TmpExe = Join-Path $TmpDir 'MailboxAccess.exe'

        $Res = Invoke-ExeBuild -TargetExe $TmpExe -OnTick {
            param($Sec)
            $Bar.Value = [Math]::Min(70, 10 + $Sec)
            $Form.Text = "MailboxAccess $Version - Setup  (baue EXE... $Sec s)"
        }
        $Form.Text = "MailboxAccess $Version - Setup"
        if ($Res.Log) { Write-SetupLog (($Res.Log -split "`r?`n" | Where-Object { $_.Trim() } | ForEach-Object { "  $_" }) -join "`r`n") }
        if (-not $Res.Ok) { throw 'Die EXE wurde nicht erstellt (siehe Protokoll oben).' }
        $Bar.Value = 75

        # 3. Dateien kopieren
        Write-SetupLog 'Kopiere Dateien...'
        $Exe = Join-Path $Dir 'MailboxAccess.exe'
        Copy-Item -LiteralPath $TmpExe -Destination $Exe -Force
        if (Test-Path $IconFile) { Copy-Item -LiteralPath $IconFile -Destination (Join-Path $Dir 'mailbox.ico') -Force }
        if ((Resolve-Path -LiteralPath $PSCommandPath).Path -ne (Join-Path (Resolve-Path -LiteralPath $Dir).Path 'Setup-MailboxAccess.ps1')) {
            Copy-Item -LiteralPath $PSCommandPath -Destination (Join-Path $Dir 'Setup-MailboxAccess.ps1') -Force
        }
        Remove-Item $TmpDir -Recurse -Force -ErrorAction SilentlyContinue
        $Bar.Value = 85

        # 4. Verknüpfungen (alte entfernen, neue anlegen)
        $ListFile = Join-Path $Dir 'verknuepfungen.txt'
        if (Test-Path $ListFile) {
            foreach ($L in (Get-Content -Path $ListFile -Encoding UTF8)) {
                if ($L -and $L.EndsWith('.lnk') -and (Test-Path -LiteralPath $L)) { Remove-Item -LiteralPath $L -Force -ErrorAction SilentlyContinue }
            }
        }
        $Targets = @()
        if ($ChkDesktop.Checked) { $Targets += [Environment]::GetFolderPath('Desktop') }
        if ($ChkStart.Checked)   { $Targets += [Environment]::GetFolderPath('Programs') }
        if ($ChkCustom.Checked)  { $Targets += $TxtCustom.Text.Trim() }
        $Created = @()
        foreach ($T in $Targets) {
            $Lnk = Join-Path $T 'MailboxAccess.lnk'
            New-AppShortcut -LnkPath $Lnk -ExePath $Exe -WorkDir $Dir -Version $Version
            $Created += $Lnk
            Write-SetupLog "Verknüpfung: $Lnk"
        }
        Set-Content -Path $ListFile -Value $Created -Encoding UTF8
        $Bar.Value = 92

        # 5. Apps & Features
        $Uninst = '"' + (Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe') + '" -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "' +
                  (Join-Path $Dir 'Setup-MailboxAccess.ps1') + '" -Uninstall'
        New-Item -Path $RegKey -Force | Out-Null
        $Props = @{
            DisplayName     = 'MailboxAccess'
            DisplayVersion  = $Version
            Publisher       = 'RazeAttack'
            InstallLocation = $Dir
            DisplayIcon     = "$Exe,0"
            UninstallString = $Uninst
            URLInfoAbout    = 'https://github.com/RazeAttack/MailboxExchangeGUI'
            InstallDate     = (Get-Date -Format 'yyyyMMdd')
        }
        foreach ($K in $Props.Keys) { New-ItemProperty -Path $RegKey -Name $K -Value $Props[$K] -PropertyType String -Force | Out-Null }
        New-ItemProperty -Path $RegKey -Name NoModify -Value 1 -PropertyType DWord -Force | Out-Null
        New-ItemProperty -Path $RegKey -Name NoRepair -Value 1 -PropertyType DWord -Force | Out-Null
        New-ItemProperty -Path $RegKey -Name EstimatedSize -Value ([int]((Get-Item $Exe).Length / 1KB)) -PropertyType DWord -Force | Out-Null
        Write-SetupLog 'Eintrag unter "Apps & Features" angelegt.'
        $Bar.Value = 100

        Write-SetupLog ''
        Write-SetupLog "Fertig: MailboxAccess $Version ist installiert."
        $Ok = $true
    } catch {
        Write-SetupLog ''
        Write-SetupLog "FEHLER: $($_.Exception.Message)"
        [void](Show-Msg "Installation fehlgeschlagen:`n`n$($_.Exception.Message)" 'OK' 'Error' $Form)
    } finally {
        $Form.UseWaitCursor = $false
        foreach ($C in @($BtnCancel, $GrpDir, $GrpLnk)) { $C.Enabled = $true }
        $BtnInstall.Enabled = -not $Ok
    }

    if ($Ok) {
        $BtnCancel.Text = 'Schließen'
        $Ans = Show-Msg "MailboxAccess $Version wurde installiert.`n`nJetzt starten?" 'YesNo' 'Information' $Form
        if ($Ans -eq 'Yes') {
            Start-Process -FilePath (Join-Path $Dir 'MailboxAccess.exe') -WorkingDirectory $Dir
            $Form.Close()
        }
    }
})

try {
    [void]$Form.ShowDialog()
} finally {
    $Form.Dispose()
    Show-Console
}

#endregion
