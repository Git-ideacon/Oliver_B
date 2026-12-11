<#
.SYNOPSIS
    Baut dist\IdeaconTools.ppam aus den Quelldateien in src\.

.DESCRIPTION
    1. Wandelt die VBA-Module (UTF-8 im Repo) in Windows-1252 um (das erwartet der VBA-Editor).
    2. Startet PowerPoint unsichtbar, importiert die Module und speichert als Add-in (.ppam).
    3. Fügt die Ribbon-Definition (customUI14.xml) in die .ppam-Datei ein.

    Voraussetzungen:
      - Windows mit PowerPoint (Microsoft 365 / 2016+)
      - PowerPoint muss geschlossen sein.
      - Das Skript erlaubt für die Dauer des Builds den Zugriff auf das VBA-Projektmodell
        (HKCU ...\PowerPoint\Security\AccessVBOM) und setzt den alten Wert danach zurück.

.EXAMPLE
    powershell -ExecutionPolicy Bypass -File build\build.ps1
#>
[CmdletBinding()]
param(
    [string]$OutputDir = (Join-Path $PSScriptRoot '..\dist')
)

$ErrorActionPreference = 'Stop'
$AddinName = 'IdeaconTools'

$root      = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path
$vbaDir    = Join-Path $root 'src\vba'
$ribbonXml = Join-Path $root 'src\ribbon\customUI14.xml'

if (Get-Process -Name POWERPNT -ErrorAction SilentlyContinue) {
    throw 'PowerPoint läuft noch. Bitte PowerPoint komplett schließen und den Build erneut starten.'
}

# Version aus modCore.bas lesen
$coreText = [IO.File]::ReadAllText((Join-Path $vbaDir 'modCore.bas'), [Text.Encoding]::UTF8)
if ($coreText -notmatch 'APP_VERSION As String = "([^"]+)"') { throw 'APP_VERSION in modCore.bas nicht gefunden.' }
$version = $Matches[1]
Write-Host "Baue $AddinName $version ..." -ForegroundColor Cyan

$work = Join-Path ([IO.Path]::GetTempPath()) ("$AddinName-build-" + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $work | Out-Null

try {
    # --- 1. Module nach Windows-1252 / CRLF konvertieren ----------------------------------
    if ($PSVersionTable.PSEdition -eq 'Core') {
        [Text.Encoding]::RegisterProvider([Text.CodePagesEncodingProvider]::Instance)
    }
    $ansi = [Text.Encoding]::GetEncoding(1252)
    $modules = Get-ChildItem -Path $vbaDir -Filter *.bas
    foreach ($m in $modules) {
        $text = [IO.File]::ReadAllText($m.FullName, [Text.Encoding]::UTF8)
        $text = $text -replace "`r?`n", "`r`n"
        [IO.File]::WriteAllText((Join-Path $work $m.Name), $text, $ansi)
    }

    # --- 2. PowerPoint: Module importieren und als .ppam speichern ------------------------
    $secKey = 'HKCU:\Software\Microsoft\Office\16.0\PowerPoint\Security'
    if (-not (Test-Path $secKey)) { New-Item -Path $secKey -Force | Out-Null }
    $oldVbom = (Get-ItemProperty -Path $secKey -Name AccessVBOM -ErrorAction SilentlyContinue).AccessVBOM
    Set-ItemProperty -Path $secKey -Name AccessVBOM -Value 1 -Type DWord

    $tmpPpam = Join-Path $work "$AddinName.ppam"
    $ppt = $null
    try {
        $ppt  = New-Object -ComObject PowerPoint.Application
        $pres = $ppt.Presentations.Add(0)          # 0 = msoFalse -> ohne Fenster
        foreach ($m in $modules) {
            [void]$pres.VBProject.VBComponents.Import((Join-Path $work $m.Name))
            Write-Host "  + $($m.Name)"
        }
        $pres.SaveAs($tmpPpam, 30)                  # 30 = ppSaveAsOpenXMLAddin
        $pres.Close()
    }
    finally {
        if ($ppt) {
            $ppt.Quit()
            [void][Runtime.InteropServices.Marshal]::ReleaseComObject($ppt)
        }
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        if ($null -eq $oldVbom) {
            Remove-ItemProperty -Path $secKey -Name AccessVBOM -ErrorAction SilentlyContinue
        } else {
            Set-ItemProperty -Path $secKey -Name AccessVBOM -Value $oldVbom -Type DWord
        }
    }

    # --- 3. Ribbon-XML in die .ppam (ZIP) einfügen -----------------------------------------
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem

    $utf8NoBom = New-Object Text.UTF8Encoding($false)
    $zip = [IO.Compression.ZipFile]::Open($tmpPpam, [IO.Compression.ZipArchiveMode]::Update)
    try {
        function Write-ZipEntry([string]$name, [byte[]]$bytes) {
            $existing = $zip.GetEntry($name)
            if ($existing) { $existing.Delete() }
            $entry  = $zip.CreateEntry($name)
            $stream = $entry.Open()
            try { $stream.Write($bytes, 0, $bytes.Length) } finally { $stream.Dispose() }
        }
        function Read-ZipXml([string]$name) {
            $entry  = $zip.GetEntry($name)
            $stream = $entry.Open()
            try {
                $doc = New-Object Xml.XmlDocument
                $doc.Load($stream)
                return $doc
            } finally { $stream.Dispose() }
        }
        function Get-XmlBytes([Xml.XmlDocument]$doc) {
            $ms = New-Object IO.MemoryStream
            $settings = New-Object Xml.XmlWriterSettings
            $settings.Encoding = $utf8NoBom
            $writer = [Xml.XmlWriter]::Create($ms, $settings)
            $doc.Save($writer); $writer.Dispose()
            return $ms.ToArray()
        }

        # 3a. customUI14.xml
        Write-ZipEntry 'customUI/customUI14.xml' ([IO.File]::ReadAllBytes($ribbonXml))

        # 3b. Beziehung in _rels/.rels
        $relNs   = 'http://schemas.openxmlformats.org/package/2006/relationships'
        $relType = 'http://schemas.microsoft.com/office/2007/relationships/ui/extensibility'
        $rels = Read-ZipXml '_rels/.rels'
        $already = $rels.DocumentElement.ChildNodes | Where-Object { $_.Type -eq $relType }
        if (-not $already) {
            $rel = $rels.CreateElement('Relationship', $relNs)
            $rel.SetAttribute('Id', 'rIdIdeaconUI')
            $rel.SetAttribute('Type', $relType)
            $rel.SetAttribute('Target', 'customUI/customUI14.xml')
            [void]$rels.DocumentElement.AppendChild($rel)
            Write-ZipEntry '_rels/.rels' (Get-XmlBytes $rels)
        }

        # 3c. Content-Type für .xml sicherstellen
        $ctNs = 'http://schemas.openxmlformats.org/package/2006/content-types'
        $ct = Read-ZipXml '[Content_Types].xml'
        $hasXml = $ct.DocumentElement.ChildNodes | Where-Object { $_.LocalName -eq 'Default' -and $_.Extension -eq 'xml' }
        if (-not $hasXml) {
            $def = $ct.CreateElement('Default', $ctNs)
            $def.SetAttribute('Extension', 'xml')
            $def.SetAttribute('ContentType', 'application/xml')
            [void]$ct.DocumentElement.PrependChild($def)
            Write-ZipEntry '[Content_Types].xml' (Get-XmlBytes $ct)
        }
    }
    finally {
        $zip.Dispose()
    }

    # --- 4. Ergebnis nach dist\ kopieren -----------------------------------------------------
    New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
    $outFile = Join-Path (Resolve-Path $OutputDir).Path "$AddinName.ppam"
    Copy-Item -Path $tmpPpam -Destination $outFile -Force
    Copy-Item -Path (Join-Path $root 'install\install.ps1')   -Destination $OutputDir -Force
    Copy-Item -Path (Join-Path $root 'install\install.cmd')   -Destination $OutputDir -Force
    Copy-Item -Path (Join-Path $root 'install\uninstall.ps1') -Destination $OutputDir -Force
    Set-Content -Path (Join-Path $OutputDir 'version.txt') -Value $version -Encoding ASCII

    Write-Host ''
    Write-Host "Fertig: $outFile" -ForegroundColor Green
    Write-Host 'Installieren mit: dist\install.cmd'
}
finally {
    Remove-Item -Path $work -Recurse -Force -ErrorAction SilentlyContinue
}
