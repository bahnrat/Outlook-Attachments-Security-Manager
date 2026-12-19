# Outlook Anhangmanager

Ein VSTO-Add-In für das **klassische Outlook**, mit dem sich die von Outlook gesperrten Anhang-Dateitypen bequem über einen eigenen Tab im Menüband freigeben oder zusätzlich sperren lassen, ganz ohne Registry-Editor.

*English summary: A VSTO add-in for classic Outlook that adds a ribbon tab to edit the `Level1Remove` / `Level1Add` attachment security settings per user. German UI.*

<!-- Screenshot einfügen: ![Anhangmanager](docs/screenshot.png) -->

## Was macht das Add-In?

Outlook blockiert Anhänge mit bestimmten Endungen (z. B. `.exe`, `.bat`, `.js`). Gesteuert wird das über zwei Registry-Werte unter

```
HKEY_CURRENT_USER\Software\Microsoft\Office\<Version>\Outlook\Security
```

| Wert | Wirkung |
|---|---|
| `Level1Remove` | gibt standardmäßig gesperrte Dateitypen frei |
| `Level1Add` | sperrt zusätzliche Dateitypen |

Der Anhangmanager zeigt alle Dateitypen als Checkboxen an, liest die aktuellen Werte ein und schreibt sie wieder zurück.

- Eigener Tab **„Anhangmanager“** im Outlook-Menüband
- Umschaltung zwischen Level1Remove und Level1Add
- Erkennt die Outlook-Version automatisch
- Behält Einträge bei, die von Hand in die Registry geschrieben wurden
- Warnt, wenn eine **Gruppenrichtlinie** die Einstellung überschreibt
- Fragt bei ungespeicherten Änderungen nach

> **Änderungen werden erst nach einem Neustart von Outlook wirksam.**

## ⚠️ Sicherheitshinweis

Die Sperre gefährlicher Dateitypen ist ein wichtiger Schutz vor Schadsoftware. Gib nur Dateitypen frei, die du wirklich brauchst, und öffne Anhänge nur von Absendern, denen du vertraust. Die Nutzung erfolgt auf eigene Verantwortung.

Auf Firmenrechnern werden diese Einstellungen oft per Gruppenrichtlinie vorgegeben. Kläre die Nutzung dort vorher mit deiner IT.

## Voraussetzungen

- Windows 10 oder 11
- **Klassisches Outlook** (Microsoft 365, Office 2016–2024), 32 oder 64 Bit
  Das *neue Outlook* unterstützt keine VSTO-Add-Ins.
- .NET Framework 4.7.2 und die VSTO-Laufzeit (bei aktuellem Office/Windows meist schon vorhanden)

## Installation

1. Unter [Releases](../../releases) die Datei `AnhangManager-Setup-x.y.z.exe` herunterladen.
2. Outlook schließen.
3. Setup ausführen (Administratorrechte erforderlich).
4. Outlook starten, der Tab **„Anhangmanager“** erscheint.

Deinstallation über *Einstellungen → Apps → Outlook Anhangmanager*.

**Hinweis:** Das Add-In ist nicht mit einem kommerziellen Zertifikat signiert. Bei eingeschalteter *intelligenter App-Steuerung* (Windows 11) wird es deshalb blockiert.

## Selbst erstellen

1. **Visual Studio** (Community reicht) mit der Workload **„Microsoft 365-Entwicklung“** bzw. „Office/SharePoint-Entwicklung“ inklusive VSTO installieren.
2. Repository klonen und die `.vbproj` öffnen.
3. *Projekt → Eigenschaften → Signierung*: **„ClickOnce-Manifeste signieren“** → **eigenes Testzertifikat erstellen**. (Das Zertifikat ist absichtlich nicht im Repository enthalten.)
4. Konfiguration **Release** → *Projektmappe neu erstellen*.
5. Zum Testen: **F5** startet Outlook mit dem Add-In.
6. Installationsdatei: [Inno Setup](https://jrsoftware.org/isinfo.php) installieren, `AnhangManager-Setup.iss` öffnen → *Compile*. Ergebnis: `Setup\AnhangManager-Setup-x.y.z.exe`.

Die Verweise auf Outlook/Office zeigen auf die Interop-Assemblies im GAC
(`C:\Windows\assembly\GAC_MSIL\...`), die jede Office-Installation mitbringt.

### Projektaufbau

| Datei | Inhalt |
|---|---|
| `ThisAddIn.vb` | Einstieg, übergibt Outlook das Menüband |
| `AnhangRibbon.vb` | Menüband-Tab (Ribbon-XML) und Button-Callback |
| `FrmAnhangManager.vb` | Fenster und Registry-Logik; Liste der Dateitypen ganz oben |
| `AnhangManager-Setup.iss` | Inno-Setup-Skript für die Installationsdatei |

Dateitypen ergänzen: Listen `GruppeGesperrt` / `GruppeErlaubt` oben in `FrmAnhangManager.vb`.

## Mitmachen

Verbesserungsvorschläge, Fehlermeldungen und Pull Requests sind willkommen:

- **Fehler oder Idee?** → [Issue anlegen](../../issues). Bitte Windows-, Office-Version und Bitness (32/64) angeben.
- **Code beitragen?** → Fork, Änderung in eigenem Branch, Pull Request.

## Herkunft

Entstanden aus einer VBA-UserForm für Outlook, die als VSTO-Add-In neu umgesetzt wurde.

## Lizenz

[MIT](LICENSE)
