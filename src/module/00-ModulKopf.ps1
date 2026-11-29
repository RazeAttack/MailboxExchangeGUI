#region ===== Modul: Kopf =====
<#
    MailboxAccess - PowerShell-Modul
    Wird mit build\Build-Module.ps1 aus src\ und src\module\ erzeugt (nicht direkt bearbeiten).
    Projekt: https://github.com/RazeAttack/MailboxExchangeGUI
#>

$ErrorActionPreference = 'Stop'

$script:AppVersion = '0.0.0'   # wird beim Build durch die Version aus src\00-Header.ps1 ersetzt
$script:RepoSlug   = 'RazeAttack/MailboxExchangeGUI'
$script:IsModule   = $true

# Standardwerte (änderbar mit Set-MailboxAccessOption)
$script:CachePath        = Join-Path $env:LOCALAPPDATA 'EXOMailboxAccess\cache.xml'
$script:MaxCacheAgeHours = 1
$script:MaxFullAgeDays   = 7

$script:DiagDir = Join-Path $env:LOCALAPPDATA 'EXOMailboxAccess'
function Write-DiagLog([string]$File, [string]$Text) {
    try {
        if (-not (Test-Path $script:DiagDir)) { New-Item -ItemType Directory -Path $script:DiagDir -Force | Out-Null }
        Add-Content -Path (Join-Path $script:DiagDir $File) -Value ("{0:yyyy-MM-dd HH:mm:ss}  {1}`r`n" -f (Get-Date), $Text) -Encoding UTF8
    } catch { }
}
function Show-DiagError([string]$Text) {
    try {
        Add-Type -AssemblyName System.Windows.Forms
        [void][System.Windows.Forms.MessageBox]::Show($Text, 'MailboxAccess - Fehler', 'OK', 'Error')
    } catch { }
}

# TLS 1.2 erzwingen - .NET Framework (Windows PowerShell 5.1) nutzt sonst ggf. veraltete Protokolle
[System.Net.ServicePointManager]::SecurityProtocol =
    [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12

#endregion
