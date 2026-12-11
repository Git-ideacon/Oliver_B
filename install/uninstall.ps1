<#
.SYNOPSIS
    Entfernt Ideacon Tools für den aktuellen Benutzer.
#>
$ErrorActionPreference = 'Stop'
$AddinName = 'IdeaconTools'

if (Get-Process -Name POWERPNT -ErrorAction SilentlyContinue) {
    throw 'Bitte zuerst PowerPoint schließen.'
}

Remove-Item -Path "HKCU:\Software\Microsoft\Office\16.0\PowerPoint\AddIns\$AddinName" -Recurse -ErrorAction SilentlyContinue
Remove-Item -Path (Join-Path $env:APPDATA "Microsoft\AddIns\$AddinName.ppam") -ErrorAction SilentlyContinue

Write-Host 'Ideacon Tools wurde entfernt.' -ForegroundColor Green
