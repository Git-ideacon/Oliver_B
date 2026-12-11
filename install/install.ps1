<#
.SYNOPSIS
    Installiert bzw. aktualisiert Ideacon Tools für den aktuellen Benutzer.

.DESCRIPTION
    - Kopiert IdeaconTools.ppam nach %APPDATA%\Microsoft\AddIns (vertrauenswürdiger Speicherort)
    - Entfernt die "Aus dem Internet"-Markierung (sonst blockiert Office die Makros)
    - Registriert das Add-in, damit PowerPoint es bei jedem Start automatisch lädt
    Keine Administratorrechte nötig. Für ein Update einfach erneut ausführen.

.PARAMETER Source
    Pfad zur .ppam-Datei. Standard: IdeaconTools.ppam im selben Ordner wie dieses Skript
    (funktioniert auch von einem Netzlaufwerk / SharePoint-Sync-Ordner aus).
#>
[CmdletBinding()]
param(
    [string]$Source = (Join-Path $PSScriptRoot 'IdeaconTools.ppam')
)

$ErrorActionPreference = 'Stop'
$AddinName = 'IdeaconTools'

if (-not (Test-Path $Source)) { throw "Add-in-Datei nicht gefunden: $Source" }

if (Get-Process -Name POWERPNT -ErrorAction SilentlyContinue) {
    Write-Host 'PowerPoint ist geöffnet. Bitte PowerPoint schließen und danach eine Taste drücken ...' -ForegroundColor Yellow
    [void][Console]::ReadKey($true)
    if (Get-Process -Name POWERPNT -ErrorAction SilentlyContinue) { throw 'PowerPoint läuft noch - Installation abgebrochen.' }
}

$addinDir = Join-Path $env:APPDATA 'Microsoft\AddIns'
New-Item -ItemType Directory -Path $addinDir -Force | Out-Null
$target = Join-Path $addinDir "$AddinName.ppam"

Copy-Item -Path $Source -Destination $target -Force
Unblock-File -Path $target

$key = "HKCU:\Software\Microsoft\Office\16.0\PowerPoint\AddIns\$AddinName"
New-Item -Path $key -Force | Out-Null
Set-ItemProperty -Path $key -Name Path     -Value $target
Set-ItemProperty -Path $key -Name AutoLoad -Value 1 -Type DWord

$versionFile = Join-Path (Split-Path $Source) 'version.txt'
$version = if (Test-Path $versionFile) { (Get-Content $versionFile -TotalCount 1).Trim() } else { '' }

Write-Host ''
Write-Host "Ideacon Tools $version installiert." -ForegroundColor Green
Write-Host 'Beim nächsten Start von PowerPoint erscheint die Registerkarte "Ideacon".'
