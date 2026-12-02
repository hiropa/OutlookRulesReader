# OutlookRulesReader

> **Windows/C#-Portierung** der ursprünglichen Swift-Bibliothek von Hugh Bellamy
> ([hughbe/OutlookRulesReader](https://github.com/hughbe/OutlookRulesReader), MIT-Lizenz).
> Diese Version enthält eine WPF-Anwendung und einen Single-File-Build (self-contained, win-x64).
> Details: [Port README (C#/.NET 8, WPF, Windows)](#port-readme-cnet-8-wpf-windows).

# OutlookRulesReader

OutlookRulesReader reads and writes Outlook rules (.rwz) files, the files made by Outlook's **Export Rules**.

## Features

- **Every format:** Outlook 97 through Outlook 2019 and Microsoft 365, which still writes the Outlook 2010 format. Files can be converted between formats; like Outlook, converting to an older format leaves out rules that format can't store.
- **Every condition, action and exception** Outlook defines (115 kinds), with typed parameters.
- **Readable rules:** `rule.text` describes a rule in the Rules Wizard's own words.
- **Exact round trips:** every file that reads is written back byte for byte, so rules can be edited without disturbing anything else.
- **Safe on any input:** malformed files throw a specific error and never crash. This is checked by fuzzing every sample file. Rules from newer versions of Outlook that the library can't read are kept rather than failing the file.
- **Tested** on macOS and Linux against 330 sample files exported from real versions of Outlook.

## Outlook Rules Wizard File (.rwz) Specification
The specification for Outlook rules (.rwz) files is in [spec/Rules.md](spec/Rules.md). It explains how to read and write the format from the ground up, with a worked example, and records which version of Outlook added each part of it. It says which details have been verified against the sample files in `Tests/OutlookRulesReaderTests/Resources`, which are inferred, and which are still unknown.

What Outlook does with rules is described alongside it:

- [spec/Running.md](spec/Running.md): when Outlook runs rules, how each condition is tested and what each action does.
- [spec/ServerRules.md](spec/ServerRules.md): how rules are shared with an Exchange server.
- [spec/Storage.md](spec/Storage.md): where Outlook keeps its copy of the rules, and the rules it creates itself.
- [spec/RulesWizard.md](spec/RulesWizard.md): the Rules Wizard and its dialogs.
- [spec/Import.md](spec/Import.md): importing rules from Outlook Express.

The evidence from Outlook's own code, with the address of every function cited, is in [spec/Decompilation.md](spec/Decompilation.md). Earlier experimental notes are in [docs/RWZ Format.pdf](docs/RWZ%20Format.pdf).

## Installation

OutlookRulesReader is a Swift package. You can't import it from a single `.swift` file run with `swift file.swift`, so create a package that depends on it.

1. Create a new executable package:

   ```sh
   mkdir RulesDump && cd RulesDump
   swift package init --type executable --name RulesDump
   ```

2. Add OutlookRulesReader as a dependency in `Package.swift`:

   ```swift
   // swift-tools-version:5.5
   import PackageDescription

   let package = Package(
       name: "RulesDump",
       dependencies: [
           .package(name: "OutlookRulesReader", url: "https://github.com/hughbe/OutlookRulesReader", .branch("main")),
       ],
       targets: [
           .target(name: "RulesDump", dependencies: ["OutlookRulesReader"]),
       ]
   )
   ```

   (Once a release newer than `1.0.0` is tagged, use `from: "<version>"` instead of `.branch("main")`.)

3. Replace the contents of `Sources/RulesDump/main.swift` with the example below.

4. Run it, passing the path to your rules file:

   ```sh
   swift run RulesDump ~/Documents/MyRules.rwz
   ```

To get a `.rwz` file, use **File → Manage Rules & Alerts → Options → Export Rules…** in Outlook for Windows.

## Example Usage

This reads a rules file and prints each rule the way Outlook's Rules Wizard describes it:

```swift
import Foundation
import OutlookRulesReader

guard CommandLine.arguments.count > 1 else {
    print("usage: RulesDump <path-to-file>.rwz")
    exit(1)
}

let rules = try OutlookRules(contentsOf: URL(fileURLWithPath: CommandLine.arguments[1]))
for rule in rules.rules {
    print("\(rule.name)\(rule.enabled ? "" : " (disabled)")")
    print(rule.text)
    print()
}
```

Example output:

```
Invoices
Apply this rule after the message arrives
from Hugh Bellamy or Accounts
and with 'invoice' or 'bill' in the subject
assign it to the Finance category
and stop processing more rules
except if it has an attachment
```

`rule.text` uses the wording Outlook's Rules Wizard uses for each condition, action and exception, recorded in the specification. `element.text` describes a single element, and `identifier.textTemplate` gives the wording with its placeholder, such as "from *people or public group*".

To work with the details instead, cast `element.parameter` to its type:

```swift
for rule in rules.rules {
    for element in rule.conditions + rule.actions + rule.exceptions {
        if let words = element.parameter as? StringParameter {
            print("\(element.identifier): \(words.value)")
        } else if let folder = element.parameter as? FolderParameter {
            print("\(element.identifier): \(folder.folderName)")
        } else if let addresses = element.parameter as? AddressParameter {
            print("\(element.identifier): \(addresses.recipients.compactMap { $0.displayName })")
        }
    }
}
```

Each rule has a `name`, an `enabled` flag, and `conditions`, `actions` and `exceptions`. Rules made with the Outlook 97 Rules Wizard also record the wizard template they came from in `templateName`. Each of those is a `RuleElement` with an `identifier` (what the element is) and `parameters` (its details). Cast `element.parameter` to the matching type, such as `StringParameter`, `FolderParameter` or `AddressParameter`, to read them. See the [tests](Tests/OutlookRulesReaderTests) for an example of every kind of condition, action and exception. `identifier.parameterType` says which parameter type an element takes, and `print(rules)` prints every rule with its elements and parameters.

People and public groups (`AddressParameter`) are lists of MAPI properties. `recipients` decodes the common ones: `displayName`, `addressType`, `emailAddress`, `smtpAddress`, `entryId` and `recipientType`.

Folders, templates and address books are identified by MAPI entry IDs. These are kept exactly as stored (`folderEntryIdBytes`, `storeEntryIdBytes`, `messageEntryIdBytes`, `entryIdBytes`) and decoded on demand (`folderEntryId` and so on), which is nil for an entry ID that can't be decoded.

Every file the library reads is written back byte for byte, including values Outlook itself never writes, such as a boolean stored as 5. The `Bool` properties are backed by `raw…` properties that hold the stored value.

Rules can be edited and written back to a file. The rest of the file (template directory, server settings) is kept:

```swift
var rules = try OutlookRules(contentsOf: URL(fileURLWithPath: "Rules.rwz"))
rules.rules[0].enabled = false
rules.rules.append(Rule(eventFlags: .afterReceived, name: "Tidy invoices", conditions: [
    RuleElement(identifier: .specificWordsInSubjectCondition, parameter: StringParameter(value: "invoice"))
], actions: [
    RuleElement(identifier: .deleteAction)
]))
try rules.write(to: URL(fileURLWithPath: "Rules.rwz"))
```

`getData()` returns the file's bytes instead. `write(to:version:)` and `getData(version:)` write the file in the format of a specific Outlook version, such as `.outlook2007`.

Like Outlook's own Export Rules, writing to an older format leaves out every rule that contains a condition, action or exception that format can't store, since that version of Outlook would fail to load the file. `unsupportedRules(in:)` lists the rules that would be left out.

### Errors

A file that can't be read throws an `OutlookRulesReadError` saying why, such as `unknownElement(identifier:)` or `dataSizeMismatch(dataSize:actualSize:)`, or `DataStreamError.noSpace` if it ends early. Malformed input throws; it never crashes.

In the Outlook 2002 and later formats, each rule records its size, so a rule whose elements this library can't read (for example, one using an element from a later version of Outlook) is kept rather than failing the whole file. Its `unparsedReason` says why, and it is written back unchanged.

## Contributing
All contributions to the specification and the implementation library are welcome and encouraged!

---

<a name="port-readme-cnet-8-wpf-windows"></a>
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
