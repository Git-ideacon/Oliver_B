# Ideacon Tools – PowerPoint-Add-in

Eigene Registerkarte **„Ideacon“** in PowerPoint mit Werkzeugen zum schnellen Ausrichten,
Angleichen und Positionieren von Objekten – nach dem Vorbild von *PowerOn*.

**Grundregel (wie bei PowerOn):** Das **zuletzt markierte Objekt ist die Referenz.**
Jede Funktion lässt sich mit **Strg+Z in einem Schritt** rückgängig machen.

---

## 1. Konzept: Wie wird das Add-in gebaut?

### Technologie-Entscheidung

| Variante | Vorteile | Nachteile | Fazit |
|---|---|---|---|
| **VBA-Add-in (.ppam) + eigenes Ribbon** | Voller Zugriff aufs PowerPoint-Objektmodell; Markierungsreihenfolge („zuletzt markiert = Referenz“) verfügbar; keine Server/Lizenzen; eine einzige Datei; ihr könnt selbst im VBA-Editor weiterentwickeln | Nur Desktop-PowerPoint (Windows, eingeschränkt Mac); Makro-Richtlinien beachten | **✅ gewählt** |
| VSTO-Add-in (C#/.NET) | Sehr mächtig, professionelle Installer | Visual Studio, Installer/Zertifikat nötig, deutlich mehr Aufwand, nur Windows | später möglich |
| Office Web-Add-in (JavaScript) | Läuft auch in PowerPoint Online/Mac, zentrale Verteilung über M365-Admin | Braucht HTTPS-Webserver; Shape-API eingeschränkt (z.B. kein Zugriff auf Raster/Führungslinien, Markierungsreihenfolge nicht garantiert) | für diesen Zweck ungeeignet |

PowerOn selbst ist nach allem, was das Handbuch zeigt („Macros“, VBA-Dialoge), ebenfalls ein VBA-Add-in.

### Architektur

```
src/vba/*.bas            VBA-Quellcode (Text, versioniert in Git)
src/ribbon/customUI14.xml  Definition der Registerkarte "Ideacon"
        │
        ▼  build/build.ps1  (auf einem Windows-PC mit PowerPoint)
dist/IdeaconTools.ppam   fertiges Add-in  + install.cmd / install.ps1 / version.txt
        │
        ▼  install.cmd  (Doppelklick, keine Adminrechte)
%APPDATA%\Microsoft\AddIns\IdeaconTools.ppam  → lädt automatisch bei jedem PowerPoint-Start
```

Der Code liegt als **Text** im Repo (nicht nur in der Binärdatei). Dadurch sind Änderungen
nachvollziehbar, mehrere Personen können mitarbeiten und jede Version ist reproduzierbar baubar.

### Verteilung in der Firma

1. **Selbst nutzen:** `build.ps1` ausführen → `dist\install.cmd` doppelklicken.
2. **Kolleg:innen:** Den Inhalt von `dist\` in einen gemeinsamen Ordner legen
   (Netzlaufwerk, SharePoint/Teams-Ordner). Jede:r führt einmal `install.cmd` aus.
3. **Updates:** Neue Version bauen, `dist\` im gemeinsamen Ordner ersetzen, Kolleg:innen
   führen `install.cmd` erneut aus. (Geplant: automatischer Update-Hinweis beim Start.)
4. **Größerer Rollout (IT):** Verteilung per Intune/GPO möglich – gleiche zwei Schritte:
   Datei nach `%APPDATA%\Microsoft\AddIns` kopieren + Registry-Eintrag
   `HKCU\Software\Microsoft\Office\16.0\PowerPoint\AddIns\IdeaconTools` (`Path`, `AutoLoad=1`).

**Makro-Sicherheit:** `%APPDATA%\Microsoft\AddIns` ist standardmäßig ein vertrauenswürdiger
Speicherort, und `install.ps1` entfernt die „Aus dem Internet“-Markierung. Falls eure IT nur
**signierte Makros** erlaubt, braucht es ein Code-Signing-Zertifikat (Signieren im VBA-Editor
unter *Extras → Digitale Signatur*) – das klären wir bei Bedarf mit der IT.

---

## 2. Funktionen (Version 0.1)

| Gruppe | Funktion | Verhalten |
|---|---|---|
| **Ausrichten** | Links / Zentriert / Rechts / Oben / Mitte / Unten | an der **Referenz** (zuletzt markiert) – nicht wie PowerPoint am äußersten Objekt |
| **Größe** | Gleiche Höhe / Gleiche Breite | von der Referenz; Bilder mit gesperrtem Seitenverhältnis werden **nicht** verzerrt |
| | Gleiche Größe | Breite **und** Höhe der Referenz (verzerrt Bilder) |
| | Breite = Höhe / Höhe = Breite | je Objekt (z.B. Quadrat/Kreis erzeugen) |
| **Strecken** | links / rechts / oben / unten | zieht eine Kante bis zur Kante der Referenz, die Gegenkante bleibt |
| **Position** | Anheften ↓ ↑ → ← | setzt Objekte in **Markierungsreihenfolge** lückenlos aneinander |
| | Tauschen (Ecke / Mitte) | vertauscht die Position von genau zwei Objekten |
| | Klonen | exakte Kopie an derselben Stelle (z.B. für Kreispfeile) |
| **Abstand** | Feld „mm“ + Horizontal / Vertikal | exakt gleicher Abstand (in mm) zwischen allen Objekten, sortiert nach Lage |
| **Auswählen** | Gleicher Typ / Gleiche Farbe / Alle Textfelder | markiert passende Objekte der aktuellen Folie |

---

## 3. Bauen (einmalig bzw. nach jeder Code-Änderung)

Voraussetzung: Windows + PowerPoint (Microsoft 365), PowerPoint geschlossen.

```bash
powershell -ExecutionPolicy Bypass -File build\build.ps1
```

Das Skript importiert die Module in eine unsichtbare PowerPoint-Instanz, speichert als
`.ppam`, fügt das Ribbon ein und legt alles in `dist\` ab. Für die Dauer des Builds erlaubt es
den Zugriff auf das VBA-Projektmodell (Registry `AccessVBOM`) und setzt ihn danach zurück.

Danach installieren:

```bash
dist\install.cmd
```

Deinstallieren: `dist\uninstall.ps1` (bzw. `install\uninstall.ps1`).

> **Hinweis:** Die `.bas`-Dateien sind UTF-8 (wegen Umlauten). Das Build-Skript wandelt sie
> automatisch in das vom VBA-Editor erwartete Format um. Bitte nicht manuell im VBA-Editor
> importieren, sonst werden Umlaute falsch dargestellt.

## 4. Weiterentwickeln

1. Code in `src/vba/*.bas` ändern (z.B. in VS Code), neue Buttons in `src/ribbon/customUI14.xml`.
2. Jeder Button ruft `Ribbon_OnAction` auf → in `modRibbon.bas` die neue Control-ID zuordnen.
3. Version in `modCore.bas` (`APP_VERSION`) erhöhen, bauen, installieren, testen.

**Fehlersuche Ribbon:** *Datei → Optionen → Erweitert → Allgemein → „Fehler von Add-In-Benutzeroberflächen anzeigen“*
aktivieren – dann meldet PowerPoint Fehler in der Ribbon-XML.

| Modul | Inhalt |
|---|---|
| `modCore` | Markierung lesen (Reihenfolge!), Undo, Einheiten, Einstellungen, Version |
| `modRibbon` | Ribbon-Callbacks, Zuordnung Button → Funktion |
| `modAlign` | Ausrichten, Größe, Strecken |
| `modPosition` | Anheften, Gleiche Abstände, Tauschen, Klonen |
| `modSelect` | Auswählen nach Typ / Farbe / Textfeld |

---

## 5. Roadmap (nächste Ausbaustufen, angelehnt an PowerOn)

- [ ] **Eigene Icons** im Ideacon-Look statt Office-Standardsymbolen
- [ ] **Fill Up** – Lücken zwischen Objekten auffüllen
- [ ] **Grid Each / Grid Group** – an Satzspiegel/Führungslinien des Masters ausrichten bzw. darauf aufziehen
- [ ] **Gleiche Abstände** mit Optionen „an Auswahl anpassen / an Satzspiegel anpassen“
- [ ] **Position Painter** – Position/Größe merken und auf andere Objekte (auch auf anderen Folien) übertragen
- [ ] **Bild ersetzen** (Format/Position übernehmen), **Vollbild-Bild** mit Zuschnitt
- [ ] **Objekt teilen** (Raster aus n×m Objekten mit Abstand)
- [ ] Pfeilspitzen und Eckenrundungen angleichen, Flagge/Sticker positionieren
- [ ] Text-Werkzeuge: Sprache setzen, Innenabstände, Zeilen-/Absatzabstand
- [ ] Gedrehte Objekte korrekt behandeln (sichtbarer Rahmen statt Grundrahmen)
- [ ] Automatischer Update-Hinweis beim Start
