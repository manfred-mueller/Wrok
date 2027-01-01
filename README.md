![dunkles wrok icon](/Properties/wrok_black.ico?raw=true "Dunkles Wrok-Symbol")

**Wrok** ist ein Rollenspielclient für Grok™ – modern, portabel und WebView2-basiert.

## Installation

Einfach per WinGet:

```bash
winget install --id NASS.Wrok
```

### Voraussetzungen

* **Windows 10 (64 Bit) oder neuer**
* **Microsoft Edge WebView2 Runtime** — unter Windows 11 vorinstalliert. Fehlt sie unter Windows 10, bleibt das Fenster leer; sie lässt sich per `winget install Microsoft.EdgeWebView2Runtime` oder [von Microsoft](https://developer.microsoft.com/microsoft-edge/webview2/) nachinstallieren.
* **Grok-Konto** — die Anmeldung erfolgt regulär im eingebetteten Browser.
* Eine .NET-Installation ist **nicht** nötig; die Laufzeit ist im Programm enthalten.

Er arbeitet komplett ohne API-Zugriff und bietet folgende Funktionen:

* Bis zu zehn frei belegbare Makros je Profil, erreichbar über **F1** bis **F10** (im Tray-Menü einschaltbar)
* Makro-Variablen: `{input}`, `{date}`, `{time}`, `{day}`, `{username}`, `{clipboard}`, `{slot:N}`, `{slot:G/N}`
* Boss-Taste **Strg + Leertaste** (sofortiges Minimieren/Wiederherstellen)
* Panikschalter **Strg + Umschalt + Leertaste** beendet Wrok sofort, ohne Nachfrage
* Medien-Menü mit zehn Mediengruppen zu je zehn Slots, abrufbar per **Strg+1** bis **Strg+9** und **Strg+0**, **F12** / **Umschalt+F12** schalten zum nächsten / vorherigen Slot
* Medienansicht für Bilder, Videos und Audio, links auf voller Bildschirmhöhe – Videos im Endlos-Loop
* Automatische Fensterminimierung nach einstellbarem Inaktivitäts-Zeitraum
* Speichern von Fenstergröße, -position und Maximierungsstatus
* Vollautomatische Anpassung an Windows Dark/Light-Mode (inkl. Tray-Icon und Titelleiste)
* Intelligentes Löschen der gespeicherten Daten (mit Auswahl: nur Cache oder alles)
* Optionaler Start mit Windows
* Update-Hinweis beim Start (abschaltbar)
* Anzeige der Grok-Rate-Limits
* Tray-Menü mit Schnellzugriff auf alle wichtigen Funktionen

**NASS e.K. und Wrok sind in keiner Weise mit Grok™, xAI oder X® (ehemals Twitter) verbunden.**  
Alle in dieser Software verwendeten Markennamen und Bezeichnungen sind eingetragene Warenzeichen und Marken der jeweiligen Eigentümer und dienen nur der Beschreibung.

## Kurzanleitung

### Tray-Menü

* **Makros** — aktives Profil wählen, Makros senden und bearbeiten, *Makros Import/Export*
* **Medien** — Mediengruppe wählen, Slots abspielen und bearbeiten, Links als Dateien sichern, Gruppe importieren/exportieren
* **Einstellungen → App** — Inaktivität, F-Tasten für Makros, Mit Windows starten, Passwörter im Browser merken, Mikrofon sperren (Grok bekommt kein Mikrofon, z. B. damit der Sprachmodus beim Verbinden von Kopfhörern nicht anspringt), Proxy, Nach Updates suchen
* **Einstellungen → Medienschutz** — Ordnersperre, Verschlüsselung (EFS), Schlüsselsicherung
* **Einstellungen → Grok** — öffnet Groks eigene Einstellungsseite
* **Werkzeuge** — Rate Limits, Gelöschte Chats wiederherstellen, Dateien verwalten, Medienordner öffnen, Medien exportieren, Medien aufräumen, Daten löschen
* **Über Wrok / Handbuch** — Version, Update-Prüfung, dieses Handbuch

### Makro-Profile

Zehn benennbare Sätze zu je zehn Makros, etwa für verschiedene Figuren oder Szenarien. Bei eingeschalteten F-Tasten für Makros wechseln `Strg+Umschalt+F1` bis `Strg+Umschalt+F10` direkt zu Profil 1 bis 10. Das „aktive“ Profil ist das, das im Tray-Menü gerade ausgewählt ist. Im Menü erscheinen nur benutzte Profile; *Neues Profil* wechselt zum ersten leeren, fragt gleich nach dem Namen und öffnet danach das Makro-Menü.

**Mediengruppe koppeln:** *Makros → \[aktives Profil] → Mediengruppe* ordnet dem Profil eine Mediengruppe zu. Wechselst du zu diesem Profil (per Menü oder `Strg+Umschalt+F`-Taste), wird die Gruppe mit aktiv. Mehrere Profile dürfen dieselbe Gruppe nutzen; ein Gruppenwechsel ändert das Profil nicht.

Der erste Eintrag im Makro-Menü trägt den Namen des aktiven Profils und klappt zu den übrigen auf.

* **Wechseln:** *Makros → \[aktives Profil]* → Linksklick auf ein anderes Profil
* **Umbenennen:** *Makros → \[aktives Profil] → Aktives Profil umbenennen*
* **Zurücksetzen:** *Aktives Profil zurücksetzen* leert Name und alle zehn Makros des gerade aktiven Profils. Ein geleertes Profil verschwindet aus dem Menü, sobald ein anderes aktiv ist.
* Import und Export beziehen sich auf das aktive Profil, sofern du nicht *Alle Profile exportieren* wählst.

### Makros

* **Bearbeiten:** Rechtsklick auf ein Makro im Tray-Menü.
* **Über das Menü senden:** Linksklick fügt den Text ein und sendet ihn (Text + Enter).
* **Ohne Enter senden:** Linksklick + Umschalt (oder Alt) fügt den Text ein, sendet aber **kein** Enter.
* **Hotkeys:** `F1` bis `F10` senden die zehn Makros des aktiven Profils direkt. Die Funktion ist standardmäßig aus und lässt sich im Tray-Menü unter „F-Tasten für Makros (F1-F10)“ einschalten. Dann sind die Browser-Tastenkürzel im Hauptfenster deaktiviert. `Strg+F5` lädt die Seite neu.

#### Makro-Variablen

Makrotext darf folgende Platzhalter enthalten, die unmittelbar vor dem Senden aufgelöst werden:

|Variable|Wird ersetzt durch|
|-|-|
|`{input}`|Wert, nach dem ein Dialog fragt. Abbrechen verwirft den Sendevorgang.|
|`{input:Frage}`|Dasselbe, aber der Dialog zeigt deine eigene Beschriftung.|
|`{input:Frage=Vorgabe}`|Dasselbe, der Dialog ist mit „Vorgabe" vorausgefüllt – `Strg+Enter` übernimmt sie.|
|`{date}`|Aktuelles Datum (`TT.MM.JJJJ`)|
|`{time}`|Aktuelle Uhrzeit (`HH:MM`)|
|`{day}`|Voller Wochentagsname, deutsch (z. B. „Montag")|
|`{username}`|Windows-Benutzername|
|`{clipboard}`|Aktueller Text aus der Zwischenablage|
|`{slot:N}`|Nichts – nach dem Senden zeigt das Medienfenster Slot N (1–10) der aktiven Mediengruppe. Besteht das Makro nur daraus, wird nur der Slot gezeigt.|
|`{slot:G/N}`|Wie `{slot:N}`, aber Slot N aus Gruppe G (1–10), z. B. `{slot:2/3}`. So kann das Makro einer Figur Medien aus einer anderen Gruppe zeigen. Die aktive Gruppe bleibt; `F12` blättert danach in Gruppe G.|

Der Eingabedialog ist mehrzeilig und in der Größe veränderbar: `Enter` erzeugt einen Zeilenumbruch, **`Strg+Enter` sendet**, `Esc` bricht ab.

Verschieden beschriftete Eingaben fragt Wrok nacheinander einzeln ab; gleich beschriftete nur einmal, der Wert steht dann an jeder Stelle. Bleibt eine Eingabe leer, entsteht kein doppeltes Leerzeichen, und eine Zeile, die nur aus dem Platzhalter bestand, fällt weg.

Beispiel: `Hallo Schlingeline, es ist jetzt {time} und {input: Text}`

Mit Vorgabe: `Wir haben {input:Wie viele Minuten?=30} Minuten.`

### Medienansicht

Bilder und Videos aus Grok lassen sich in einem eigenen Fenster öffnen, das links auf voller Bildschirmhöhe erscheint, während Wrok den Rest einnimmt. Es ist immer höchstens ein Medienfenster offen — ein neues ersetzt das bisherige.

* **Über die Medien-Slots:** siehe *Medien-Menü*.
* **Per Tastenkombination:** Rechtsklick auf das Medium in Grok → *Bildadresse kopieren*, dann `Strg+Ö`.
* **Lokale Dateien:** Bild, Video oder Audio im Explorer kopieren (`Strg+C` oder *Als Pfad kopieren*), dann `Strg+Ö`. Unterstützt werden JPG, PNG, BMP, GIF, TIFF und ICO, MP4, M4V, WebM, MOV und OGV sowie MP3, M4A, AAC, WAV, OGG, OPUS und FLAC. Auch lokal geöffnete Medien gelten danach als „zuletzt geöffnet“.
* **Zuletzt geöffnetes erneut anzeigen:** `Strg+Ö` drücken, wenn nichts Brauchbares in der Zwischenablage steht. Bilder werden lokal unter `%LOCALAPPDATA%\\Wrok\\media\\view` zwischengespeichert und öffnen daher ohne Netzwerk und ohne gültige Sitzung.
* **Audio** (z. B. Musik oder Geräuschkulisse in einem Slot) läuft ebenfalls im Endlos-Loop. Statt eines Bildes zeigt das Medienfenster das Wrok-Logo, das während der Wiedergabe pulsiert, darunter Gruppe und Slot. `F11`, Haltepunkte und Geschwindigkeit wirken wie bei Videos.
* **Videos** laufen im Endlos-Loop mit Ton. `F11` wechselt zwischen Pause und Wiedergabe, auch wenn das Hauptfenster den Fokus hat. Haltepunkte in eckigen Klammern hinter der Adresse (siehe Medien-Menü) halten das Video an den angegebenen Zeiten an. Solange das Medienfenster offen ist, sind im Hauptfenster die Browser-Tastenkürzel deaktiviert (z. B. Zoom mit Strg+Plus).

Tastenkürzel im Medienfenster:

|Taste|Wirkung|
|-|-|
|`Esc`|Schließen|
|`+` / `-`|Zoomen (Bilder)|
|`0`|100 % (Bilder)|
|`Strg+F`|Einpassen (Bilder)|
|`F11`|Pause / Wiedergabe (Videos)|
|`F12` / `Umschalt+F12`|Nächster / vorheriger belegter Slot der Gruppe (auch im Hauptfenster)|
|`Strg+Plus` / `Strg+Minus`|Geschwindigkeit in 0,25er-Stufen, 0,25× bis 1,75× (Videos, auch im Hauptfenster)|
|`Strg+Rücktaste`|Geschwindigkeit 1× (Videos, auch im Hauptfenster)|
|`Strg+P`|Anheften (immer im Vordergrund)|

Ziehen mit der linken Maustaste verschiebt ein Bild.

### Medien-Menü

Es gibt zehn Mediengruppen, etwa für verschiedene Geschichten oder Figuren. Jede Gruppe hat zehn Slots mit Namen und Adresse. Die Adresse kann ein Link oder eine lokale Datei sein, Video oder Bild. Lokale Dateien liegen im Ordner der Gruppe innerhalb des geschützten Medienordners (siehe *Medienschutz*); der Ordner trägt den Namen der Gruppe. Liegt eine Datei woanders, bietet Wrok an, sie dorthin zu kopieren. Liegt dieselbe Datei dort schon, wird sie wiederverwendet. Dateien, die kein Slot mehr verwendet, entfernt *Werkzeuge → Medien aufräumen…* (siehe *Medienschutz*).

Der erste Eintrag im Medien-Menü trägt den Namen der aktiven Gruppe und klappt zu den übrigen auf – wie bei den Makro-Profilen. Leere Gruppen sind ausgeblendet; *Neue Gruppe* wechselt zur ersten freien, fragt gleich nach dem Namen und öffnet danach das Medien-Menü mit der neuen Gruppe. Umgeschaltet wird nur über das Tray-Menü.

* **Abspielen:** Linksklick auf einen Slot im Menü *Medien* oder `Strg+1` bis `Strg+9` (Slot 1–9) bzw. `Strg+0` (Slot 10) der aktiven Gruppe. Das gilt auch aus dem Medienfenster heraus.
* **Slot aus einer anderen Gruppe:** `Strg+Umschalt` halten und zwei Ziffern drücken – erst die Gruppe (1–9, 0 = 10), dann den Slot (1–9, 0 = 10). `2` `3` zeigt Slot 3 aus Gruppe 2, `0` `5` Slot 5 aus Gruppe 10. Die aktive Gruppe bleibt; `F12` blättert danach in dieser Gruppe weiter. Die zweite Ziffer darf auch ohne Umschalt kommen (innerhalb von 1,5 Sekunden), die Ziffern im Nummernblock zählen ebenfalls.
  *Hinweis:* Windows reserviert `Strg+Umschalt+0` für den Wechsel des Tastaturlayouts und gibt es nicht an Programme weiter. Für Slot 10 deshalb nach der Gruppe Umschalt loslassen und `Strg+0` drücken, für Gruppe 10 die `0` im Nummernblock nehmen. Oder unter *Einstellungen → Zeit und Sprache → Eingabe → Erweiterte Tastatureinstellungen → Abkürzungstasten für Eingabesprachen → Tastenfolge ändern* beide Kürzel auf „Nicht zugewiesen“ setzen.
* **Weiterschalten:** `F12` zeigt den nächsten, `Umschalt+F12` den vorherigen belegten Slot – in der Gruppe, aus der das gerade gezeigte Medium stammt, ringsum (nach Slot 10 wieder Slot 1), Bilder eingeschlossen. Ist etwas anderes offen (z. B. über `Strg+Ö`), beginnt `F12` beim ersten, `Umschalt+F12` beim letzten belegten Slot der aktiven Gruppe. Ohne Medienfenster passiert nichts. Der Fenstertitel zeigt Gruppe und Slot, z. B. „Meine Story · 3: Strand“.
* **Rechtsklick auf einen Slot:** kleines Menü mit *Bearbeiten…*, *Nach oben*, *Nach unten* und *Leeren*. Danach öffnet sich das Medien-Menü wieder, nach *Bearbeiten…* auch bei Abbrechen. Die Datei eines geleerten Slots bleibt liegen, bis *Werkzeuge → Medien aufräumen…* sie entfernt.
* **Umbenennen:** *Medien → \[aktive Gruppe] → Aktive Gruppe umbenennen*. Der Gruppenordner zieht mit um.
* **Links als Dateien sichern:** *Medien → Links als Dateien sichern…* listet die Slots der aktiven Gruppe, die auf Links zeigen. Die ausgewählten werden über die Grok-Anmeldung heruntergeladen und im Gruppenordner abgelegt; der Slot zeigt danach auf die Datei, Haltepunkte bleiben erhalten. Das klappt nur bei direkten Bild- oder Videolinks.
* **Import/Export:** *Medien → Gruppe importieren/exportieren*. *Gruppe exportieren* schreibt die aktive Gruppe als ZIP (höchste Kompression) mit Namen, Slots und allen lokalen Dateien, *Alle Gruppen exportieren* alle zehn in eine Datei – ideal als Datensicherung. *Importieren* erkennt selbst, was die Datei enthält: Bei einer einzelnen Gruppe fragt Wrok, ob sie **in eine neue Gruppe** (erste freie, mit dem Namen aus der Sicherung; Wrok wechselt dorthin) oder **in die aktive Gruppe** (ersetzt deren Slots) soll. Eine Gesamtsicherung ersetzt alle Gruppen; die Dateien landen jeweils im Gruppenordner. Exportdateien bis Wrok 1.9 (`.json`, ohne Dateien) lassen sich weiterhin importieren.

### Medienschutz

Bilder und Videos liegen gemeinsam in `%LOCALAPPDATA%\\Wrok\\media`. *Werkzeuge → Medienordner öffnen* öffnet ihn, *Werkzeuge → Medien exportieren…* kopiert alle Medien unverschlüsselt in einen frei wählbaren Ordner (z. B. für eine Datensicherung). *Werkzeuge → Medien aufräumen…* listet die Dateien auf, die kein Medien-Slot mehr verwendet; die ausgewählten werden endgültig gelöscht, danach verschwinden leere Unterordner.

Unter *Einstellungen → Medienschutz*:

* **Medienordner sperren, solange Wrok minimiert ist** (Standard: an) — Schutz gegen Neugierige. Solange Wrok minimiert ist oder nicht läuft, lässt sich der Ordner im Explorer nicht öffnen. Das ist keine Verschlüsselung. Beim Deinstallieren hebt Wrok die Sperre auf. Wurde bei der Windows-Abfrage (UAC) ein *anderes* Administratorkonto eingegeben oder hat ein weiterer Windows-Benutzer Wrok genutzt, bleibt dessen Ordner gesperrt; dann hilft `icacls "%LOCALAPPDATA%\Wrok\media" /remove:d "%USERNAME%"` in einer Eingabeaufforderung des betroffenen Benutzers.
* **Medienordner verschlüsseln (EFS)** — Windows-Dateiverschlüsselung, an das Windows-Konto gebunden. Schützt gegen andere Konten und ausgebaute Festplatten, nicht aber gegen jemanden an der entsperrten Sitzung. Nicht verfügbar unter Windows Home.
* **Browserdaten verschlüsseln (EFS)** — verschlüsselt den Browser-Zwischenspeicher, in dem Grok-Medien landen. Wirkt ab dem nächsten Start.
* **EFS-Schlüssel sichern…** — startet den Windows-Assistenten. Ohne Sicherung sind verschlüsselte Dateien z. B. nach einer Windows-Neuinstallation verloren.

### Tabs: Bots und Grok

Sobald du einen Bot öffnest, bekommt das Hauptfenster eine Tab-Leiste. **Tab 1** zeigt Bot-Seiten (`grok.com/bot/…`), **Tab 2** alle anderen grok.com-Seiten. Wrok ordnet jede Seite automatisch zu — Links, die ein neues Fenster öffnen würden, genauso wie normale Seitenwechsel. Ein Bot aus der Seitenleiste landet also immer in Tab 1, „Neuer Chat" und normale Chats in Tab 2.

* Wechseln per Klick oder `Strg+Tab`. Makros, `{input}`, `{slot:…}`, `Strg+Ziffern`, F11 und F12 wirken im sichtbaren Tab.
* Rechts- oder Doppelklick auf einen Tab: **Tab umbenennen…** (leer = Standardname „Bots" bzw. „Grok").
* Jeder Tab merkt sich die zuletzt geöffnete Seite; Wrok startet in Tab 1 auf dem zuletzt benutzten Bot.
* Links zu anderen Webseiten öffnen im Standardbrowser. Anmeldefenster (Google, Apple, X, xAI) bleiben wie bisher.

### Boss-Taste

`Strg+Leertaste` minimiert das Fenster sofort in den Infobereich; erneutes Drücken holt es zurück.

Ein offenes Medienfenster verschwindet mit — auch wenn es angeheftet ist — und kehrt beim Zurückholen samt Anheftung wieder. Die automatische Minimierung bei Inaktivität und das Schließen über das Fenster-X verhalten sich genauso. Ein echtes Sitzungsende — Abmelden, Herunterfahren, Update — beendet Wrok dagegen wirklich.

### Daten löschen

*Werkzeuge → Daten löschen* bietet zwei Möglichkeiten:

* **Nur Cache löschen** — Bilder, Skripte und andere zwischengespeicherte Daten; du bleibst angemeldet.
* **Alles löschen** — zusätzlich Cookies und Anmeldedaten (du wirst abgemeldet) sowie das zuletzt geöffnete Bild samt gespeicherter Adresse.

Zusätzlich ankreuzbar: **alle Makroprofile leeren**, standardmäßig abgewählt. Nicht betroffen sind Fenstergröße, Inaktivitätszeit und die übrigen Programmeinstellungen.

Sinnvoll bei Darstellungsfehlern, Anmeldeproblemen oder wenn eine saubere Sitzung nötig ist.

### Updates

Wrok sieht beim Start (höchstens einmal täglich) nach, ob auf GitHub eine neuere Version vorliegt, und zeigt dann einen Hinweis im Infobereich sowie einen Menüeintrag zur Release-Seite. Es wird nichts heruntergeladen — die Aktualisierung läuft weiter über WinGet bzw. den Installer.

* **Manuell prüfen:** im Info-Dialog (*Über Wrok*) auf *Nach Updates suchen*.
* **Abschalten:** *Einstellungen → App → Nach Updates suchen*. Die Prüfung kontaktiert dabei GitHub.

### Fehlerbehebung und Tipps

* Wird Text nicht abgeschickt: sicherstellen, dass die Seite vollständig geladen und das Eingabefeld sichtbar ist.
* **DevTools öffnen:** `Strg+F12` öffnet die WebView2-Entwicklerwerkzeuge zur Prüfung von DOM und Konsole.
* **Vollbild:** `Strg+F11` schaltet das Vollbild um.
* **Haltepunkte:** Hinter einer Video-Adresse steht eine Liste in eckigen Klammern, z. B. `https://… [5, 35, 1:41]`. Das Video hält bei jeder Zeit an, `F11` setzt bis zum nächsten Punkt fort. Zeiten in Sekunden oder als `m:ss`. Ein Eintrag mit `x` legt die Startgeschwindigkeit fest, z. B. `[0.5x, 5, 35]` (0,25 bis 1,75 in 0,25er-Stufen, Dezimalpunkt statt Komma).
* **Seite zoomen:** `Strg` + Mausrad, oder `Strg` + `+`/`-`, solange kein Medienfenster offen ist. Die Zoomstufe wird gemerkt.
* **Protokoll:** Meldungen und Fehler stehen in `%LOCALAPPDATA%\\Wrok\\logs\\app.log`.

\---

**Wrok** is a roleplay web client for Grok™ – modern, portable and WebView2-based.

### Requirements

* **Windows 10 (64-bit) or newer**
* **Microsoft Edge WebView2 Runtime** — preinstalled on Windows 11. If it is missing on Windows 10 the window stays blank; install it via `winget install Microsoft.EdgeWebView2Runtime` or [from Microsoft](https://developer.microsoft.com/microsoft-edge/webview2/).
* **Grok account** — you sign in normally inside the embedded browser.
* No .NET installation required; the runtime ships with the application.

It works entirely without API access and offers the following features:

* Up to ten freely assignable macros per profile, reachable via **F1** to **F10** (can be switched on in the tray menu)
* Media menu with ten media groups of ten slots each, playable via **Ctrl+1** to **Ctrl+9** and **Ctrl+0**, **F12** / **Shift+F12** move to the next / previous slot
* Video stop points: add a list such as `[5, 35, 1:41]` after the video address; playback pauses at each time, **F11** continues to the next one
* Macro variables: `{input}`, `{date}`, `{time}`, `{day}`, `{username}`, `{clipboard}`, `{slot:N}`, `{slot:G/N}`
* Boss key **Ctrl + Spacebar** (instant minimize/restore)
* Panic switch **Ctrl + Shift + Spacebar** quits Wrok immediately, without a prompt
* Media viewer for images, videos and audio, left-aligned at full screen height – videos loop endlessly
* Automatic window minimization after configurable inactivity period
* Saving of window size, position and maximized state
* Full automatic adaptation to Windows Dark/Light mode (including tray icon and title bar)
* Smart clearing of stored data (with choice: cache only or everything)
* Optional start with Windows
* Update notice at startup (can be turned off)
* Grok rate limit display
* Tray menu with quick access to all important functions

**NASS e.K. and Wrok are in no way affiliated with Grok™, xAI or X® (formerly Twitter).**  
All brand names and designations used in this software are registered trademarks and brands of their respective owners and are used for descriptive purposes only.

!\[Wrok Screenshot](/Screenshot.png?raw=true "Wrok Screenshot")

## Short Manual

### Tray menu

* **Makros** — choose the active profile, send and edit macros, *Makros Import/Export*
* **Medien** — choose a media group, play and edit slots, save links as files, import/export group
* **Einstellungen → App** — inactivity, F-keys for macros, start with Windows, remember passwords in the browser, block microphone (Grok gets no microphone, e.g. so voice mode doesn't start when headphones connect), proxy, check for updates
* **Einstellungen → Medienschutz** — folder lock, encryption (EFS), key backup
* **Einstellungen → Grok** — opens Grok's own settings page
* **Werkzeuge** — rate limits, restore deleted chats, manage files, open media folder, export media, clean up media, delete data
* **Über Wrok / Handbuch** — version, update check, this manual

### Macro profiles

Ten named sets of ten macros each, for different characters or scenarios. With F-keys for macros switched on, `Ctrl+Shift+F1` to `Ctrl+Shift+F10` switch directly to profile 1 to 10. The "active" profile is the one currently selected in the tray menu. The menu only lists used profiles; *Neues Profil* switches to the first empty one, asks for its name right away and then opens the macro menu.

**Link a media group:** *Makros → \[active profile] → Mediengruppe* assigns a media group to the profile. Switching to this profile (via the menu or a `Ctrl+Shift+F` key) makes that group active too. Several profiles may share a group; switching the group does not change the profile.

The first entry of the macro menu carries the active profile's name and expands to the others.

* **Switch:** *Makros → \[active profile]* → left-click another profile.
* **Rename:** *Makros → \[active profile] → Aktives Profil umbenennen*.
* **Reset:** *Aktives Profil zurücksetzen* clears the name and all ten macros of the currently active profile. A cleared profile disappears from the menu once another one is active.
* Import/export always refer to the active profile unless you choose *Alle Profile exportieren*.

### Macros

* **Edit:** Right-click a macro in the tray menu.
* **Send via menu:** Left-click a macro to insert its text and send it (Send + Enter).
* **Send without Enter:** Left-click + Shift (or Alt) inserts the text but does NOT send Enter.
* **Hotkeys:** `F1` to `F10` send the ten macros of the active profile directly. This is off by default and can be switched on in the tray menu under "F-Tasten für Makros (F1-F10)". While it is on, the browser shortcuts in the main window are disabled. `Ctrl+F5` reloads the page.

#### Macro variables

Macro text may contain the following placeholders, which are resolved right before sending:

|Variable|Replaced with|
|-|-|
|`{input}`|Value you are asked for in a dialog. Cancelling aborts sending.|
|`{input:Question}`|Same, but the dialog shows your own label.|
|`{input:Question=Default}`|Same, with the dialog pre-filled with "Default" – `Ctrl+Enter` accepts it.|

The input dialog is multi-line and resizable: `Enter` inserts a line break, **`Ctrl+Enter` sends**, `Esc` aborts.

| `{date}` | Current date (`dd.MM.yyyy`) |
| `{time}` | Current time (`HH:mm`) |
| `{day}` | Full weekday name, in German (e.g. "Montag"), regardless of UI language |
| `{username}` | Windows user name |
| `{clipboard}` | Current clipboard text |
| `{slot:N}` | Nothing – after sending, the media window shows slot N (1–10) of the active media group. If the macro consists only of it, only the slot is shown. |
| `{slot:G/N}` | Like `{slot:N}`, but slot N of group G (1–10), e.g. `{slot:2/3}`. A character's macro can thus show media from another group. The active group stays; `F12` then pages through group G. |

Inputs with different labels are asked one after another; identical labels are asked once and the value goes into every spot. An empty input leaves no double space, and a line that held only the placeholder is removed.

Example: `Hallo Schlingeline, es ist jetzt {time} und {input: Text}`

With a default: `Wir haben {input:Wie viele Minuten?=30} Minuten.`

### Media viewer

Images and videos from Grok can be opened in a separate window that is placed on the left at full screen height, while Wrok fills the remaining space. There is always at most one media window — a new image or video replaces the content of the existing window.

* **Via the media slots:** see *Media menu*.
* **Open by hotkey:** Right-click the media in Grok → *Copy image/video address*, then press `Ctrl+Ö`.
* **Reopen the last item:** Press `Ctrl+Ö` with nothing usable in the clipboard. Images are cached locally under `%LOCALAPPDATA%\\Wrok\\media\\view`, so they reopen without network or session.
* **Audio** (e.g. music or ambience in a slot) loops as well. Instead of a picture the media window shows the Wrok logo, which pulses during playback, with group and slot below it. `F11`, stop points and speed work as for videos.
* **Videos** play with sound in an endless loop. `F11` toggles pause and play, even while the main window has focus. Stop points in square brackets after the address (see the media menu) pause the video at the given times. While the media window is open, the browser shortcuts in the main window (e.g. Ctrl+Plus zoom) are disabled.

Keyboard shortcuts inside the viewer:

|Key|Action|
|-|-|
|`Esc`|Close|
|`+` / `-`|Zoom (images)|
|`0`|100 % (images)|
|`Ctrl+F`|Fit to window (images)|
|`F11`|Pause / play (videos)|
|`F12` / `Shift+F12`|Next / previous filled slot of the group (also in the main window)|
|`Ctrl+Plus` / `Ctrl+Minus`|Speed in steps of 0.25, 0.25× to 1.75× (videos, also in the main window)|
|`Ctrl+Backspace`|Speed 1× (videos, also in the main window)|
|`Ctrl+P`|Pin (always on top)|

Drag with the left mouse button to pan an image.

### Media menu

There are ten media groups, e.g. for different stories or characters. Each group has ten slots with a name and an address. The address can be a link or a local file, video or image. Local files are kept in the group's folder inside the protected media folder (see *Media protection*); the folder is named after the group. If a file is elsewhere, Wrok offers to copy it there. If the same file is already there, it is reused. Files no slot uses any more are removed with *Werkzeuge → Medien aufräumen…* (see *Media protection*).

The first entry of the media menu shows the name of the active group and expands to the others – just like the macro profiles. Empty groups are hidden; *Neue Gruppe* switches to the first free one, asks for its name right away and then opens the media menu with the new group. Groups are switched in the tray menu only.

* **Play:** Left-click a slot in the *Media* menu or press `Ctrl+1` to `Ctrl+9` (slots 1–9) or `Ctrl+0` (slot 10) of the active group. This also works from the media window.
* **Slot from another group:** hold `Ctrl+Shift` and press two digits – first the group (1–9, 0 = 10), then the slot (1–9, 0 = 10). `2` `3` shows slot 3 of group 2, `0` `5` slot 5 of group 10. The active group stays; `F12` then pages through that group. The second digit may also come without Shift (within 1.5 seconds); numpad digits count too.
  *Note:* Windows reserves `Ctrl+Shift+0` for switching the keyboard layout and does not pass it on to programs. For slot 10, release Shift after the group and press `Ctrl+0`; for group 10 use the numpad `0`. Or set both shortcuts to "Not assigned" under *Settings → Time & language → Typing → Advanced keyboard settings → Input language hot keys → Change key sequence*.
* **Next/previous:** `F12` shows the next, `Shift+F12` the previous filled slot – in the group the current medium comes from, wrapping around, images included. If something else is open (e.g. via `Ctrl+Ö`), `F12` starts with the first, `Shift+F12` with the last filled slot of the active group. Without a media window nothing happens. The window title shows group and slot, e.g. "My story · 3: Beach".
* **Right-click a slot:** small menu with *Edit…*, *Move up*, *Move down* and *Clear*. Afterwards the media menu opens again, after *Edit…* even when cancelled. The file of a cleared slot stays until *Werkzeuge → Medien aufräumen…* removes it.
* **Rename:** *Medien → \[active group] → Aktive Gruppe umbenennen*. The group folder is renamed along with it.
* **Save links as files:** *Medien → Links als Dateien sichern…* lists the slots of the active group that point to links. The selected ones are downloaded through your Grok sign-in and stored in the group folder; the slot then points to the file, stop points are kept. This only works for direct image or video links.
* **Import/Export:** *Medien → Gruppe importieren/exportieren*. *Export group* writes the active group as a ZIP (maximum compression) with its name, slots and all local files, *Export all groups* all ten into one file – ideal as a backup. *Import* detects what the file contains: for a single group Wrok asks whether it goes **into a new group** (the first free one, with the name from the backup; Wrok switches to it) or **into the active group** (replacing its slots). A full backup replaces all groups; the files go into the group folders. Export files up to Wrok 1.9 (`.json`, without files) can still be imported.

### Media protection

Images and videos are kept together in `%LOCALAPPDATA%\\Wrok\\media`. *Werkzeuge → Medienordner öffnen* opens it, *Werkzeuge → Medien exportieren…* copies all media unencrypted to a folder of your choice (e.g. for a backup). *Werkzeuge → Medien aufräumen…* lists the files no media slot uses any more; the selected ones are deleted permanently, then empty subfolders are removed.

Under *Einstellungen → Medienschutz*:

* **Lock media folder while Wrok is minimized** (default: on) — protection against curious eyes. While Wrok is minimized or not running, the folder cannot be opened in Explorer. This is not encryption. Uninstalling Wrok removes the lock. If a *different* administrator account was entered at the Windows prompt (UAC), or another Windows user used Wrok, that folder stays locked; run `icacls "%LOCALAPPDATA%\Wrok\media" /remove:d "%USERNAME%"` in a command prompt of the affected user.
* **Encrypt media folder (EFS)** — Windows file encryption, tied to your Windows account. Protects against other accounts and removed drives, but not against someone at your unlocked session. Not available on Windows Home.
* **Encrypt browser data (EFS)** — encrypts the browser cache where Grok media ends up. Takes effect on the next start.
* **Back up EFS key…** — starts the Windows wizard. Without a backup, encrypted files are lost e.g. after reinstalling Windows.

### Tabs: Bots and Grok

Once you open a bot, the main window gets a tab bar. **Tab 1** shows bot pages (`grok.com/bot/…`), **tab 2** all other grok.com pages. Wrok assigns every page automatically — links that would open a new window as well as ordinary page changes. A bot from the sidebar always ends up in tab 1, "New chat" and normal chats in tab 2.

* Switch by clicking or with `Ctrl+Tab`. Macros, `{input}`, `{slot:…}`, `Ctrl+digits`, F11 and F12 act on the visible tab.
* Right-click or double-click a tab: **Rename tab…** (empty = default name "Bots" or "Grok").
* Each tab remembers the last page it showed; Wrok starts tab 1 on the bot you used last.
* Links to other websites open in your default browser. Sign-in windows (Google, Apple, X, xAI) work as before.

### Boss key

* Press `Ctrl+Space` to instantly minimize the window to the tray (and press it again to restore it).
* An open media window is hidden along with it — even when pinned — and comes back pinned as before. The inactivity timer and closing via the window's X behave the same way. A real session end — logging off, shutting down, an update — closes Wrok for good instead of parking it.

### Delete data

* *Werkzeuge → Daten löschen* offers a choice:

  * **Nur Cache löschen** — images, scripts and other cached data; you stay signed in.
  * **Alles löschen** — additionally cookies and login data (you will be signed out) plus the last opened image together with its stored address.
* An extra checkbox clears **all macro profiles**; unchecked by default. Not affected: window size, inactivity timeout and the remaining program settings.
* Use this when you see rendering issues, login problems, or need a clean session.

### Updates

At startup (at most once a day) Wrok checks GitHub for a newer version and then shows a tray notice plus a menu entry linking to the release page. Nothing is downloaded — the update itself goes through WinGet or the installer.

* **Check manually:** in the info dialog (*About Wrok*), click *Check for updates*.
* **Turn it off:** *Einstellungen → App → Check for updates*. The check contacts GitHub.

### Troubleshooting \& Tips

* If text is not sent: ensure the page is fully loaded and the editor is visible.
* **Open DevTools:** `Ctrl+F12` opens the WebView2 developer tools to inspect the DOM and console.
* **Fullscreen:** `Ctrl+F11` toggles fullscreen.
* **Stop points:** Add a list in square brackets after a video address, e.g. `https://… [5, 35, 1:41]`. Playback pauses at each time; `F11` continues to the next one. Times in seconds or as `m:ss`. An entry ending in `x` sets the starting speed, e.g. `[0.5x, 5, 35]` (0.25 to 1.75 in steps of 0.25).
* **Zoom the page:** `Ctrl` + mouse wheel, or `Ctrl` + `+`/`-` while no media window is open. The zoom level is remembered.
* **Logs:** Runtime messages and logs are written to `%LOCALAPPDATA%\\Wrok\\logs\\app.log`.

### Quick operation overview

Left-clicking a macro and using the hotkeys behave the same: the app inserts the text and then attempts to submit it by clicking the send button or sending a real OS Enter keystroke. Some web editors ignore synthetic JS keyboard events; therefore the host application falls back to sending an actual Enter via the input simulator when necessary.

