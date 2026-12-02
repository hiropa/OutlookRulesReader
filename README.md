# OutlookRulesReader for Windows

Eine portierte und erweiterte Version von [hughbe/OutlookRulesReader](https://github.com/hughbe/OutlookRulesReader)
(Original: Swift-Bibliothek, MIT-Lizenz, © Hugh Bellamy) als C#/.NET-8-Anwendung mit WPF-GUI.

[English](#english) | [Deutsch](#deutsch)

<a name="english"></a>
## English

OutlookRulesReader reads and writes Outlook rules files (`.rwz`) for Outlook 97 through 2019/Microsoft 365.
This repository contains a C# port of the Swift library plus a Windows WPF application.

### Features

- Reads and writes all rule file formats from Outlook 97 to Outlook 2019/Microsoft 365
- All 115 conditions, actions and exceptions with typed parameters
- Rules described in the wording of Outlook's Rules Wizard
- Byte-exact round trips: reading and writing a file reproduces the original bytes
- Unknown/unparsed rules and parameters are preserved byte for byte (no data loss)
- MAPI entry IDs are kept as raw bytes
- Format conversion; rules a format cannot store are reported (like Outlook's export)

### WPF application

- Open `.rwz` files via dialog or drag & drop; recent files
- Rule list with enabled checkbox, event and a warning icon for unparsed rules; reorder via drag & drop or up/down
- Detail view: conditions / actions / exceptions as readable sentences with editable parameters
- Unknown parameters are shown as hex, read-only, and never destroyed
- Add, duplicate, delete, rename rules; add elements from all 115 types (with compatibility check)
- Search/filter over rule name and rule text
- Save with a target format (Outlook 97 … M365); warning with the list of unsavable rules; `.bak` backup before overwriting
- Hex view of the raw data; error and log tabs
- Export as text, Markdown, JSON or CSV
- Undo/redo; unsaved-changes marker
- Light/dark theme (follows the Windows setting)
- German UI, English second (resource files)
- Background loading keeps the UI responsive
- Command line: `OutlookRulesReader.exe file.rwz` opens the file directly

### Build

Requires the [.NET 8 SDK](https://dotnet.microsoft.com/download/dotnet/8.0). On Windows:

```powershell
.\build.ps1
```

The script restores, builds, tests and publishes a single-file self-contained win-x64 executable to `.\dist\OutlookRulesReader.exe`.

Manual commands:

```powershell
dotnet build csharp\OutlookRules.sln
dotnet test csharp\tests\OutlookRules.Tests\OutlookRules.Tests.csproj
dotnet publish csharp\src\OutlookRules.App\OutlookRules.App.csproj -c Release -r win-x64 --self-contained true `
    -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -p:EnableCompressionInSingleFile=true -o dist
```

The result is a single portable `OutlookRulesReader.exe`: no installer, no admin rights, no registry entries,
no additional DLLs, no runtime to install. Works on Windows 10 (1809+) and Windows 11.

### Settings

Stored as JSON. Portable mode: if a file named `portable.flag` exists next to the exe, settings are stored
next to the exe; otherwise in `%APPDATA%\OutlookRulesReader\OutlookRulesReader.settings.json`.

### Project layout

- `csharp/src/OutlookRules.Core` – GUI-independent library (reader/writer, data model, exceptions)
- `csharp/src/OutlookRules.App` – WPF application
- `csharp/tests/OutlookRules.Tests` – xUnit tests, including all 330 sample `.rwz` files

### License

The original library is Copyright © Hugh Bellamy, MIT license: [hughbe/OutlookRulesReader](https://github.com/hughbe/OutlookRulesReader).
This port keeps the MIT license; see [LICENSE](LICENSE). The Outlook file format documentation used by the
original project lives in the `spec/` directory of the original repository.

<a name="deutsch"></a>
## Deutsch

OutlookRulesReader liest und schreibt Outlook-Regeldateien (`.rwz`) von Outlook 97 bis 2019/Microsoft 365.
Dieses Repository enthält eine C#-Portierung der Swift-Bibliothek sowie eine Windows-WPF-Anwendung.

### Funktionen

- Alle Formate von Outlook 97 bis Outlook 2019/Microsoft 365 lesen und schreiben
- Alle 115 Bedingungen, Aktionen und Ausnahmen mit typisierten Parametern
- Regeln im Wortlaut des Outlook-Regel-Assistenten
- Byte-genaue Round-Trips: Lesen und Schreiben ergibt die ursprünglichen Bytes
- Nicht lesbare/unbekannte Regeln und Parameter bleiben byte-genau erhalten (kein Datenverlust)
- MAPI-Entry-IDs bleiben als Rohbytes erhalten
- Formatkonvertierung; nicht speicherbare Regeln werden gemeldet (wie Outlooks Export)

### WPF-Anwendung

- `.rwz` per Dialog oder Drag & Drop öffnen; zuletzt geöffnete Dateien
- Regelliste mit Aktiv-Checkbox, Ereignis und Warnsymbol bei nicht lesbaren Regeln; Reihenfolge per Drag & Drop oder Hoch/Runter
- Detailansicht: Bedingungen/Aktionen/Ausnahmen als lesbare Sätze mit editierbaren Parametern
- Unbekannte Parameter werden als Hex angezeigt (nur lesend) und nicht zerstört
- Regeln hinzufügen, duplizieren, löschen, umbenennen; Elemente aus allen 115 Typen hinzufügen (mit Kompatibilitätsprüfung)
- Suche/Filter über Regelname und Regeltext
- Speichern mit wählbarem Zielformat (Outlook 97 … M365); Warnung mit Liste nicht speicherbarer Regeln; `.bak`-Sicherung vor Überschreiben
- Hex-Ansicht der Rohdaten; Reiter Fehler und Protokoll
- Export als Text, Markdown, JSON oder CSV
- Rückgängig/Wiederholen; Markierung ungespeicherter Änderungen
- Hell-/Dunkelmodus (folgt der Windows-Einstellung)
- Deutsche Oberfläche, Englisch als Zweitsprache (Ressourcendateien)
- Laden im Hintergrund, Oberfläche bleibt bedienbar
- Kommandozeile: `OutlookRulesReader.exe datei.rwz` öffnet die Datei direkt

### Build

Erfordert das [.NET 8 SDK](https://dotnet.microsoft.com/download/dotnet/8.0). Unter Windows:

```powershell
.\build.ps1
```

Das Skript stellt Pakete wieder her, baut, testet und erzeugt eine einzelne self-contained win-x64-EXE unter `.\dist\OutlookRulesReader.exe`.

Manuelle Befehle:

```powershell
dotnet build csharp\OutlookRules.sln
dotnet test csharp\tests\OutlookRules.Tests\OutlookRules.Tests.csproj
dotnet publish csharp\src\OutlookRules.App\OutlookRules.App.csproj -c Release -r win-x64 --self-contained true `
    -p:PublishSingleFile=true -p:IncludeNativeLibrariesForSelfExtract=true -p:EnableCompressionInSingleFile=true -o dist
```

Das Ergebnis ist eine einzige portable `OutlookRulesReader.exe`: kein Installer, keine Adminrechte,
keine Registry-Einträge, keine zusätzlichen DLLs, keine zu installierende Laufzeit. Läuft unter
Windows 10 (1809+) und Windows 11.

### Einstellungen

Werden als JSON gespeichert. Portable Modus: Liegt neben der EXE eine Datei `portable.flag`, werden die
Einstellungen neben der EXE gespeichert; sonst in `%APPDATA%\OutlookRulesReader\OutlookRulesReader.settings.json`.

### Projektstruktur

- `csharp/src/OutlookRules.Core` – GUI-unabhängige Bibliothek (Leser/Schreiber, Datenmodell, Ausnahmen)
- `csharp/src/OutlookRules.App` – WPF-Anwendung
- `csharp/tests/OutlookRules.Tests` – xUnit-Tests, inklusive aller 330 Beispiel-`.rwz`-Dateien

### Lizenz

Die ursprüngliche Bibliothek ist Copyright © Hugh Bellamy, MIT-Lizenz:
[hughbe/OutlookRulesReader](https://github.com/hughbe/OutlookRulesReader).
Diese Portierung übernimmt die MIT-Lizenz; siehe [LICENSE](LICENSE).
