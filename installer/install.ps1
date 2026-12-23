<#
.SYNOPSIS
  Install or remove the StyleSweep Word plugin (StyleSweep.dotm) for the
  current user -- a script alternative to StyleSweepSetup.exe.

.DESCRIPTION
  Copies StyleSweep.dotm into Word's per-user STARTUP folder so Word loads
  it automatically. Any existing StyleSweep*.dotm there is removed first.
  No admin rights are required.

  The .dotm is taken from the same folder as this script if present;
  otherwise it is downloaded from the project's latest GitHub release.

.EXAMPLE
  .\install.ps1              # install (or update)
.EXAMPLE
  .\install.ps1 -Uninstall   # remove StyleSweep from Word
#>
[CmdletBinding()]
param(
    [switch]$Uninstall
)

$ErrorActionPreference = 'Stop'

# Stable URL: always points at the newest published release asset.
$DownloadUrl = 'https://github.com/markbeachill/stylesweep/releases/latest/download/StyleSweep.dotm'

$StartupDir = Join-Path $env:APPDATA 'Microsoft\Word\STARTUP'
$Target     = Join-Path $StartupDir 'StyleSweep.dotm'

function Assert-WordClosed {
    while (Get-Process -Name WINWORD -ErrorAction SilentlyContinue) {
        Write-Host 'Microsoft Word is running. Please save your work and close Word.'
        Read-Host  'Press Enter when Word is closed (or Ctrl+C to cancel)'
    }
}

if ($Uninstall) {
    Assert-WordClosed
    $existing = Get-ChildItem -Path $StartupDir -Filter 'StyleSweep*.dotm' -ErrorAction SilentlyContinue
    if ($existing) {
        $existing | Remove-Item -Force
        Write-Host "Removed $($existing.Count) StyleSweep template(s) from $StartupDir"
        Write-Host 'StyleSweep is uninstalled. It will be gone next time Word starts.'
    } else {
        Write-Host 'Nothing to remove: StyleSweep is not installed for this user.'
    }
    return
}

# --- Install -----------------------------------------------------------------

Assert-WordClosed

if (-not (Test-Path $StartupDir)) {
    New-Item -ItemType Directory -Path $StartupDir -Force | Out-Null
}

# Fetch the new template to a temporary file first, so a failed download
# leaves any existing installation untouched.
$TempFile  = [System.IO.Path]::GetTempFileName()
$localDotm = Join-Path $PSScriptRoot 'StyleSweep.dotm'
try {
    if (Test-Path $localDotm) {
        Copy-Item -Path $localDotm -Destination $TempFile -Force
        $source = "local file: $localDotm"
    } else {
        Write-Host 'Downloading latest StyleSweep.dotm from GitHub...'
        # Windows PowerShell 5.1 may not offer TLS 1.2, which GitHub requires.
        [Net.ServicePointManager]::SecurityProtocol =
            [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        Invoke-WebRequest -Uri $DownloadUrl -OutFile $TempFile -UseBasicParsing
        $source = $DownloadUrl
    }

    # Clear any previous StyleSweep template (the "fresh slate" step).
    Get-ChildItem -Path $StartupDir -Filter 'StyleSweep*.dotm' -ErrorAction SilentlyContinue |
        Remove-Item -Force
    Copy-Item -Path $TempFile -Destination $Target -Force
    Write-Host "Installed from $source"
} finally {
    Remove-Item -Path $TempFile -Force -ErrorAction SilentlyContinue
}

Write-Host ''
Write-Host "StyleSweep installed to: $Target"
Write-Host 'Start Word, press Alt+F8, and run CleanText or CleanTextAndTables.'
Write-Host 'Optional buttons: File > Options > Quick Access Toolbar > Macros.'
