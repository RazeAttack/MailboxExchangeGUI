<#
.SYNOPSIS
    Baut das PowerShell-Modul MailboxAccess aus src\ und src\module\.

.DESCRIPTION
    Ergebnis: out\MailboxAccess\
        MailboxAccess.psm1   Kern-Funktionen (src\10..80), öffentliche Befehle (src\module\90),
                             Start-MailboxAccessGui (src\91..99 als Funktion)
        MailboxAccess.psd1   Manifest (Version aus src\00-Header.ps1)
        mailbox.ico, LICENSE

    Dieselben Quelldateien erzeugen auch Get-UserMailboxAccess.ps1 (build\Merge-Source.ps1)
    und damit die EXE - es gibt nur EINE Codebasis.

.PARAMETER OutDir
    Zielordner (Standard: out\ im Repo). Darin entsteht der Unterordner MailboxAccess.

.PARAMETER Test
    Nach dem Bauen Manifest prüfen und das Modul testweise importieren.

.EXAMPLE
    .\build\Build-Module.ps1
    .\build\Build-Module.ps1 -Test
    Import-Module .\out\MailboxAccess -Force
#>
param(
    [string]$OutDir = (Join-Path $PSScriptRoot '..\out'),
    [switch]$Test
)

$ErrorActionPreference = 'Stop'
$Root   = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$Src    = Join-Path $Root 'src'
$ModSrc = Join-Path $Src 'module'
$Target = Join-Path $OutDir 'MailboxAccess'

function Read-Source([string]$Path) {
    $T = [System.IO.File]::ReadAllText($Path, [System.Text.Encoding]::UTF8)
    $T = $T.TrimStart([char]0xFEFF) -replace "`r`n", "`n"
    if (-not $T.EndsWith("`n")) { $T += "`n" }
    return $T
}

# --- Version aus dem Header ---
$Header = Read-Source (Join-Path $Src '00-Header.ps1')
$M = [regex]::Match($Header, "\`$script:AppVersion\s*=\s*'([^']+)'")
if (-not $M.Success) { throw 'AppVersion in src\00-Header.ps1 nicht gefunden.' }
$Version = $M.Groups[1].Value
Write-Host "MailboxAccess $Version" -ForegroundColor Cyan

# --- Quelldateien einteilen ---
$All  = @(Get-ChildItem -Path $Src -Filter '*.ps1' -File | Sort-Object Name)
$Core = @($All | Where-Object { $_.Name -match '^[1-8]\d-' })    # 10..89: Kernfunktionen
$Gui  = @($All | Where-Object { $_.Name -match '^9[1-9]-' })     # 91..99: Oberfläche + Arbeitsschleife
if ($Core.Count -eq 0 -or $Gui.Count -eq 0) { throw 'Quelldateien unvollständig (src\1x-8x bzw. src\91-99 fehlen).' }

$Public = @(
    'Start-MailboxAccessGui'
    'Connect-MailboxAccess'
    'Get-MailboxAccess'
    'Get-MailboxAccessor'
    'Copy-MailboxAccess'
    'Remove-MailboxAccess'
    'Update-MailboxAccessCache'
    'Get-MailboxAccessCacheInfo'
    'Export-MailboxAccessReport'
    'New-MailboxAccessShortcut'
    'Set-MailboxAccessOption'
    'Get-MailboxAccessOption'
)

$GuiHead = @'
#region ===== Modul: Start-MailboxAccessGui =====

function Start-MailboxAccessGui {
    <#
    .SYNOPSIS
        Startet die grafische Oberfläche von MailboxAccess.
    .DESCRIPTION
        Die Oberfläche läuft in einem eigenen STA-Thread, die Exchange-Abfragen in dieser Sitzung.
        Die Funktion kehrt zurück, wenn das Fenster geschlossen wird.
    .EXAMPLE
        Start-MailboxAccessGui
    .EXAMPLE
        Start-MailboxAccessGui -User max.mustermann@example.com
    #>
    [CmdletBinding()]
    param(
        [string]$User,
        [switch]$IncludeCalendar,
        [switch]$RebuildCache,
        [switch]$NoUpdateCheck
    )
    $CachePath        = $script:CachePath
    $MaxCacheAgeHours = $script:MaxCacheAgeHours
    $MaxFullAgeDays   = $script:MaxFullAgeDays
    Show-StartSplash -Text 'Lade Exchange-Online-Modul (kann einige Sekunden dauern)...'
    try {
        if (-not (Initialize-ExoModule -Gui)) { Close-StartSplash; return }
        Update-StartSplash 'Verbinde mit Exchange Online (ggf. Anmeldefenster beachten)...'
        $ConnInfo = Connect-EXOIfNeeded
        Update-StartSplash 'Lade Cache...'
        Import-AccessCache
        Update-StartSplash 'Starte Oberfläche...'
    } catch {
        Close-StartSplash
        Write-DiagLog 'start_fehler.log' $_.Exception.Message
        Show-DiagError "Start fehlgeschlagen:`n`n$($_.Exception.Message)`n`nLog: $script:DiagDir\start_fehler.log"
        throw
    }

'@

$Sb = New-Object System.Text.StringBuilder
# Hinweis: kein -replace mit Komma innerhalb von .Append(...) - das Komma wäre ein Argumenttrenner
$Head = Read-Source (Join-Path $ModSrc '00-ModulKopf.ps1')
$Head = $Head.Replace("`$script:AppVersion = '0.0.0'", "`$script:AppVersion = '$Version'")
if ($Head -notmatch [regex]::Escape("'$Version'")) { throw 'Version konnte nicht in den Modulkopf eingesetzt werden.' }
[void]$Sb.Append($Head)
foreach ($F in $Core) { [void]$Sb.Append((Read-Source $F.FullName)) }
[void]$Sb.Append((Read-Source (Join-Path $ModSrc '90-Oeffentlich.ps1')))
[void]$Sb.Append($GuiHead)
foreach ($F in $Gui) { [void]$Sb.Append((Read-Source $F.FullName)) }
[void]$Sb.Append("}`n`n#endregion`n`n")
[void]$Sb.Append("Export-ModuleMember -Function @(`n" + (($Public | ForEach-Object { "    '$_'" }) -join "`n") + "`n)`n")
$Psm1 = $Sb.ToString() -replace "`n", "`r`n"

# --- Syntax prüfen ---
$Tokens = $null; $Errors = $null
[void][System.Management.Automation.Language.Parser]::ParseInput($Psm1, [ref]$Tokens, [ref]$Errors)
if ($Errors.Count) {
    $Errors | Select-Object -First 10 | ForEach-Object { Write-Host "  Zeile $($_.Extent.StartLineNumber): $($_.Message)" -ForegroundColor Red }
    throw "MailboxAccess.psm1 enthält $($Errors.Count) Syntaxfehler."
}

# --- Ausgabe ---
if (Test-Path $Target) { Remove-Item -Path $Target -Recurse -Force }
New-Item -ItemType Directory -Path $Target -Force | Out-Null
[System.IO.File]::WriteAllText((Join-Path $Target 'MailboxAccess.psm1'), $Psm1, (New-Object System.Text.UTF8Encoding $true))
foreach ($Extra in @('mailbox.ico', 'LICENSE')) {
    $P = Join-Path $Root $Extra
    if (Test-Path $P) { Copy-Item -Path $P -Destination $Target }
}

# Release-Hinweise: Abschnitt der aktuellen Version aus dem CHANGELOG
$Notes = "Siehe https://github.com/RazeAttack/MailboxExchangeGUI/blob/main/CHANGELOG.md"
$Cl = Join-Path $Root 'CHANGELOG.md'
if (Test-Path $Cl) {
    $Txt = Read-Source $Cl
    $Sec = [regex]::Match($Txt, "(?ms)^## \[$([regex]::Escape($Version))\][^\n]*\n(.*?)(?=^## \[|\z)")
    if ($Sec.Success -and $Sec.Groups[1].Value.Trim()) { $Notes = $Sec.Groups[1].Value.Trim() }
}

$Manifest = @{
    Path                 = (Join-Path $Target 'MailboxAccess.psd1')
    RootModule           = 'MailboxAccess.psm1'
    ModuleVersion        = $Version
    Guid                 = '6f0c2b8e-3d5a-4f6e-9b1c-7a2d4e8f0a51'
    Author               = 'RazeAttack'
    CompanyName          = 'RazeAttack'
    Copyright            = "(c) $((Get-Date).Year) RazeAttack. MIT License."
    Description          = 'Exchange Online mailbox permissions: which mailboxes can a user access (FullAccess, SendAs, SendOnBehalf, calendar, room booking delegates) - reverse lookup, grant, copy, offboarding. WinForms GUI and console commands. German UI.'
    PowerShellVersion    = '5.1'
    CompatiblePSEditions = @('Desktop', 'Core')
    # Bewusst kein RequiredModules: das würde ExchangeOnlineManagement (5-20 s) schon beim Import laden.
    # Das Modul wird erst beim Verbinden geladen bzw. beim ersten GUI-Start zur Installation angeboten.
    FunctionsToExport    = $Public
    CmdletsToExport      = @()
    VariablesToExport    = @()
    AliasesToExport      = @()
    FileList             = @('MailboxAccess.psm1', 'MailboxAccess.psd1', 'mailbox.ico', 'LICENSE')
    Tags                 = @('Exchange', 'ExchangeOnline', 'Office365', 'M365', 'Mailbox', 'Permissions', 'FullAccess', 'SendAs', 'Offboarding', 'GUI', 'Windows')
    ProjectUri           = 'https://github.com/RazeAttack/MailboxExchangeGUI'
    LicenseUri           = 'https://github.com/RazeAttack/MailboxExchangeGUI/blob/main/LICENSE'
    ReleaseNotes         = $Notes
}
New-ModuleManifest @Manifest

# New-ModuleManifest schreibt UTF-16 (PS 5.1) -> auf UTF-8 mit BOM umstellen
$Psd = Join-Path $Target 'MailboxAccess.psd1'
$PsdText = Get-Content -Path $Psd -Raw
[System.IO.File]::WriteAllText($Psd, $PsdText, (New-Object System.Text.UTF8Encoding $true))

Write-Host "Modul gebaut: $Target" -ForegroundColor Green

if ($Test) {
    $Info = Test-ModuleManifest -Path $Psd -ErrorAction Stop
    $Missing = @($Public | Where-Object { -not $Info.ExportedFunctions.ContainsKey($_) })
    if ($Missing.Count) { throw "Im Manifest fehlen: $($Missing -join ', ')" }
    Write-Host "[OK]     Manifest gültig: $($Info.Name) $($Info.Version), $($Info.ExportedFunctions.Count) Befehle" -ForegroundColor Green

    $Sw   = [System.Diagnostics.Stopwatch]::StartNew()
    $Mod  = Import-Module $Psd -Force -PassThru
    $Ms   = $Sw.ElapsedMilliseconds
    $Cmds = @(Get-Command -Module MailboxAccess)
    Remove-Module MailboxAccess -Force
    $Missing = @($Public | Where-Object { $Cmds.Name -notcontains $_ })
    if ($Missing.Count) { throw "Nach dem Import fehlen: $($Missing -join ', ')" }
    Write-Host "[OK]     Import erfolgreich: $($Cmds.Count) Befehle ($($Mod.Version)) in $Ms ms" -ForegroundColor Green
}
