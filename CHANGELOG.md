# Changelog

## [2.4.0] - 2026-12-28

### Features
- **Zehn statt fünf Mediengruppen** – also 100 Slots. Bestehende Gruppen und Slots bleiben unverändert; im Medien-Menü erscheinen wie bisher nur benutzte Gruppen.
- **Gruppe 10 per Tastatur und im Makro:** `Strg+Umschalt` + `0` + Slot wählt Gruppe 10 (wie Strg+0 für Slot 10), z. B. `0` `5` = Slot 5 aus Gruppe 10. `{slot:G/N}` nimmt Gruppen 1–10 an, z. B. `{slot:10/5}`.
- **Strg+Umschalt+Gruppe+Slot großzügiger:** Die zweite Ziffer darf auch ohne Umschalt kommen, die Ziffern im Nummernblock zählen ebenfalls. Windows fängt `Strg+Umschalt+0` für den Tastaturlayout-Wechsel ab; Slot 10 geht so per `Strg+0` nach der Gruppe, Gruppe 10 per `0` im Nummernblock.
- **Import in eine neue Gruppe.** Beim Import einer einzelnen Gruppe fragt Wrok jetzt: „In neue Gruppe" legt sie in der ersten freien Gruppe an (mit dem Namen aus der Sicherung) und wechselt dorthin, „In aktive Gruppe" ersetzt wie bisher die aktive Gruppe. Ist die aktive Gruppe leer oder keine Gruppe mehr frei, bleibt es bei der bisherigen Rückfrage.

### Änderungen
- **Kein versehentlicher Sprachmodus mehr beim Senden von Makros.** Nach dem Einfügen klickte Wrok zur Sicherheit ein zweites Mal auf „Senden". War die Nachricht da schon raus, saß an dieser Stelle Groks Sprachmodus-Knopf – besonders oft, während im Medienfenster ein Video lief. Grok öffnete dann das Sprachmenü und zeigte bei gesperrtem Mikrofon „Dein Mikrofon ist blockiert". Wrok klickt jetzt nur noch, solange Text im Eingabefeld steht, und nie auf einen Sprach- oder Mikrofon-Knopf.
- **Das Medienfenster nimmt dem Hauptfenster nie mehr den Fokus.** Bisher wanderte der Fokus beim Öffnen kurz ins Medienfenster und zurück. Bei Makros mit `{slot:…}` fragte Grok dadurch mitten in der Antwort nach dem Mikrofon und zeigte bei gesperrtem Mikrofon den Hinweis „Dein Mikrofon ist blockiert“. Ein Klick ins Medienfenster aktiviert es wie gewohnt.
- Eine Sicherung „Alle Gruppen" enthält jetzt zehn Gruppen. Ältere Sicherungen mit fünf Gruppen lassen sich weiter importieren (Gruppen 6–10 werden dabei geleert); eine neue Sicherung lässt sich in Versionen vor 2.4 nur mit den ersten fünf Gruppen einlesen.

### Intern
- JS-Helper Version 22.

## [2.3.3] - 2026-12-28

### Features
- **Slots aus jeder Gruppe per Tastatur: Strg+Umschalt + Gruppe + Slot.** Strg+Umschalt halten, dann zwei Ziffern drücken – erst die Gruppe (1–5), dann den Slot (1–9, 0 = 10). `2` `3` zeigt Slot 3 aus Gruppe 2, `5` `0` Slot 10 aus Gruppe 5. Die aktive Gruppe bleibt; F12 blättert danach in der gewählten Gruppe weiter – wie bei `{slot:G/N}`. Funktioniert im Hauptfenster (beide Tabs) und im Medienfenster.

### Intern
- JS-Helper Version 19.

## [2.3.2] - 2026-12-26

### Features
- **Mikrofon sperren.** Neuer Schalter im Tray-Menü unter Einstellungen → App. Ist er an, lehnt Wrok jeden Mikrofonzugriff von grok.com ab – in beiden Tabs, ohne Rückfrage. Hilfreich, wenn Grok z. B. beim Verbinden von Bluetooth-Kopfhörern den Sprachmodus startet. Andere Programme behalten ihr Mikrofon.

## [2.3.1] - 2026-12-23

### Features
- **Vorgabewert für Eingaben: `{input:Frage=Vorgabe}`.** Der Dialog öffnet mit dem Vorgabewert, markiert; `Strg+Enter` übernimmt ihn, Tippen ersetzt ihn. Beispiel: `{input:Wie viele Minuten?=30}`.

### Änderungen
- **Leere Eingaben hinterlassen kein doppeltes Leerzeichen mehr.** Aus „für dich {input:…} getragen" wird bei leerer Eingabe „für dich getragen"; steht der Platzhalter allein in einer Zeile, verschwindet die Zeile ganz – wie bei `{slot:N}`.
- Gleiche Fragen werden weiterhin nur einmal abgefragt, verschiedene einzeln; das steht jetzt auch in README und Handbuch.

## [2.3.0] - 2026-12-21

### Features
- **Zwei Tabs: Bots und Grok.** Sobald du einen Bot öffnest, bekommt das Hauptfenster eine schlanke Tab-Leiste. Tab 1 zeigt Bot-Seiten (`grok.com/bot/…`), Tab 2 alle anderen grok.com-Seiten. Wrok ordnet jede Seite automatisch zu, bei Links, die ein neues Fenster öffnen würden, ebenso wie bei normalen Seitenwechseln. Ein Bot aus der Seitenleiste landet also immer in Tab 1, „Neuer Chat" und normale Chats in Tab 2.
- **Makros funktionieren in beiden Tabs.** F1–F10, Strg+F, Tray-Klicks, `{input}`, `{slot:…}`, Strg+Ziffern, F11 und F12 wirken im jeweils sichtbaren Tab.
- **Wechseln per Klick oder Strg+Tab.** Beide Tabs lassen sich per Rechts- oder Doppelklick umbenennen. Jeder Tab merkt sich seine zuletzt geöffnete Seite; Wrok startet in Tab 1 auf dem zuletzt benutzten Bot.
- **Links zu anderen Webseiten öffnen im Standardbrowser** statt in einem WebView2-Fenster. Anmeldefenster (Google, Apple, X, xAI) bleiben unverändert.

### Intern
- JS-Helper Version 18 (Strg+Tab).

## [2.2.1] - 2026-12-21

### Features
- **{slot:G/N}: Medien aus einer anderen Gruppe.** `{slot:2/3}` zeigt nach dem Senden Slot 3 aus Gruppe 2, ohne die aktive Gruppe zu wechseln. So kann das Makro einer Figur auf Medien einer anderen Gruppe verweisen; F12 blättert danach in dieser Gruppe weiter. `{slot:3}` bleibt wie bisher die aktive Gruppe.

### Änderungen
- **{slot:N} mitten im Satz hinterlässt kein doppeltes Leerzeichen mehr.** Aus „die Tür {slot:3} und" wird „die Tür und", aus „Tür{slot:3} und" ebenso; steht der Platzhalter allein in einer Zeile, verschwindet die Zeile ganz.

### Intern
- **Nicht committete Änderungen: gleich im Skript committen.** Das Skript zeigt die Änderungen und fragt nach einer Commit-Message; eine leere Eingabe bricht ab. Neue, noch nicht versionierte Dateien nimmt es nicht stillschweigend mit, sondern hält an.

## [2.2.0] - 2026-12-16

### Features
- **Audio im Medienfenster.** MP3, M4A, AAC, WAV, OGG, OPUS und FLAC lassen sich in Slots, per Strg+Ö und als „zuletzt geöffnet" abspielen. Statt des schwarzen Fensters zeigt Wrok sein Logo, das während der Wiedergabe pulsiert und bei Pause stillsteht; darunter stehen Gruppe und Slot. Endlos-Loop, F11, Haltepunkte und Geschwindigkeit funktionieren wie bei Videos. Auch Audio-Links ohne Dateiendung werden erkannt.
- **Links als Dateien sichern** nimmt jetzt auch Audio-Links an.

### Intern
- **publish-release.ps1 veröffentlicht nur noch vom Standard-Branch aus.** Läuft es auf einem anderen Branch, bricht es mit Anleitung zum Zusammenführen ab. Bei 2.0.0 war das Release von einem Feature-Branch aus angelegt worden, der Tag landete deshalb auf dem alten Stand von master.
- **Nicht gepushte Commits: Rückfrage statt Abbruch.** Das Skript zeigt die Commits und bietet an, sie gleich zu pushen. Fehlen lokal Commits von GitHub, bricht es mit dem Hinweis auf `git pull` ab.

## [2.1.0] - 2026-12-16

### Features
- **Makro-Profil und Mediengruppe koppeln.** Unter *Makros → [aktives Profil] → Mediengruppe* bekommt ein Profil eine feste Mediengruppe. Beim Wechsel zu diesem Profil – per Menü oder Strg+Umschalt+F-Taste – wird die Gruppe mit aktiv. Mehrere Profile dürfen dieselbe Gruppe nutzen; ein Gruppenwechsel ändert das Profil nicht.
- **Umschalt+F12: vorheriges Medium.** Das Gegenstück zu F12, im Medienfenster wie im Hauptfenster.
- **Gruppe und Slot im Fenstertitel.** Das Medienfenster zeigt, woher das Medium stammt, z. B. „Meine Story · 3: Strand".
- **Makro-Variable {slot:N}.** Nach dem Senden zeigt das Medienfenster Slot N der aktiven Mediengruppe; der Platzhalter selbst wird nicht mitgesendet. Ein Makro nur aus {slot:N} zeigt nur den Slot.
- **Alle Gruppen in einer Datei sichern.** *Alle Gruppen exportieren (ZIP)* schreibt alle fünf Gruppen samt Dateien in ein ZIP. *Importieren* erkennt selbst, ob die Datei eine Gruppe oder eine Gesamtsicherung ist.
- **Slot-Menü per Rechtsklick.** Bearbeiten, Nach oben, Nach unten und Leeren. Danach geht das Medien-Menü wieder auf, nach Bearbeiten auch bei Abbrechen.

### Änderungen
- **Wieder geöffnetes Tray-Menü erscheint am Symbol.** Nach dem Slot-Menü, „Neue Gruppe" und „Neues Profil" klappt das Menü am Tray-Symbol auf wie bei einem Rechtsklick darauf, nicht mehr dort, wo gerade die Maus steht. Die Maus bleibt, wo sie ist. Liegt das Symbol im Überlaufbereich, gilt wie bisher die Mausposition.
- **WebView2-Paket 1.0.4402.50** (vorher 1.0.4191.47).

## [2.0.0] - 2026-12-16

Wrok ist mittlerweile ein Rollenspielclient für Grok – und heißt ab dieser Version auch so.

### Features
- **Fünf Mediengruppen mit je zehn Slots.** Themenbezogene Gruppen, etwa für verschiedene Geschichten oder Figuren. Der erste Eintrag im Medien-Menü trägt den Namen der aktiven Gruppe und klappt zu den übrigen auf, wie bei den Makro-Profilen; leere Gruppen sind ausgeblendet, „Neue Gruppe" wechselt zur ersten freien. Strg+1 bis Strg+0 spielen die Slots der aktiven Gruppe.
- **Ein Ordner je Gruppe.** Lokale Dateien liegen im Medienordner in einem Unterordner mit dem Namen der Gruppe und werden relativ dazu gespeichert. Beim Umbenennen zieht der Ordner mit um. Beim Update ziehen die bisherigen Dateien in den Ordner von Gruppe 1.
- **F12: nächstes Medium.** F12 zeigt den nächsten belegten Slot der Gruppe, aus der das gerade gezeigte Medium stammt – nach Slot 10 wieder ab Slot 1, Bilder eingeschlossen. Im Medienfenster wie im Hauptfenster; ohne Medienfenster passiert nichts.
- **Gruppe als ZIP sichern und wiederherstellen.** Der Export schreibt Name, Slots und alle lokalen Dateien der aktiven Gruppe in eine ZIP-Datei (höchste Kompression), der Import legt sie wieder im Gruppenordner ab. Exportdateien bis 1.9 (JSON) lassen sich weiterhin importieren.
- **Links als Dateien sichern.** *Medien → Links als Dateien sichern…* lädt ausgewählte Bild- und Videolinks der aktiven Gruppe über die Grok-Anmeldung herunter, legt sie im Gruppenordner ab und stellt die Slots auf die Datei um. Haltepunkte und Geschwindigkeit bleiben erhalten.
- **Medien aufräumen.** *Werkzeuge → Medien aufräumen…* listet alle Dateien im Medienordner (samt Unterordnern) auf, die kein Medien-Slot mehr verwendet, mit Größe und vorausgewählt. Die ausgewählten werden endgültig gelöscht, danach verschwinden leere Unterordner.
- **Zehn statt neun Medien-Slots.** Der neue zehnte Slot liegt auf Strg+0, im Hauptfenster wie im Video-Fenster. Bestehende Slots bleiben erhalten; beim Import einer älteren Exportdatei mit neun Slots bleibt Slot 10 leer.

### Änderungen
- **„Neue Gruppe" und „Neues Profil" fragen gleich nach dem Namen.** Danach klappt das Tray-Menü mit der neuen Gruppe bzw. dem neuen Profil wieder auf, damit es sofort befüllt werden kann.
- **Neue Bezeichnung: Rollenspielclient für Grok.** In README, Über-Dialog, Handbuch und Dateibeschreibung. Das Handbuch ist neu aufgebaut, entspricht der Kurzanleitung in der README und beschreibt auch Mediengruppen, Medienschutz, Haltepunkte und den Panikschalter.
- **Strg+1 bis Strg+0 und F12 auch bei Bildern im Medienfenster.** Bisher wirkten die Slot-Tasten dort nur, wenn ein Video offen war.
- **Browser-Kürzel im Hauptfenster aus, solange das Medienfenster offen ist** – auch bei Bildern, damit F12 dort nicht die DevTools öffnet.
- **Werkzeuge → Medien exportieren** übernimmt die Gruppenordner.
- **Keine Lösch-Rückfrage mehr beim Ändern eines Slots.** Die Frage aus 1.8.1, ob eine nicht mehr verwendete Datei gelöscht werden soll, entfällt; dafür gibt es jetzt *Medien aufräumen*.
- **Geschwindigkeit 1× jetzt per Strg+Rücktaste.** Strg+0 spielt jetzt Medien-Slot 10 ab und setzt im Hauptfenster auch den Seitenzoom nicht mehr zurück. Strg+Plus und Strg+Minus bleiben unverändert.

## [1.9.0] - 2026-12-03

### Features
- **Zehn statt drei Makro-Profile, leere werden ausgeblendet.** Es gibt jetzt zehn Makro-Profile; jedes lässt sich per Strg+Umschalt+F1 bis F10 direkt aktivieren. Im Tray-Menü erscheinen nur Profile, die einen Namen oder mindestens ein Makro mit Text haben. Der neue Eintrag „Neues Profil" wechselt zum ersten leeren Profil, das danach wie gewohnt befüllt wird. Bestehende Profile und Makros bleiben beim Update unverändert erhalten.

## [1.8.1] - 2026-11-20

### Änderungen
- **Verwaiste Mediendateien aufräumen.** Wird ein Medien-Slot geändert oder geleert und verwendet kein anderer Slot mehr die bisherige Datei im Medienordner, bietet Wrok an, sie endgültig zu löschen.
- **Keine doppelten Kopien mehr.** Liegt eine Datei mit identischem Inhalt schon im Medienordner, verwendet der Slot diese, statt eine weitere Kopie wie „clip (2).mp4" anzulegen.

## [1.8.0] - 2026-11-18

### Features
- **Geschützter Medienordner.** Bilder und Videos liegen gemeinsam in `%LOCALAPPDATA%\Wrok\media`. Solange Wrok minimiert ist oder nicht läuft, lässt sich der Ordner im Explorer nicht öffnen; beim Wiederherstellen ist er sofort wieder frei. Abschaltbar unter *Einstellungen → Medienschutz*.
- **Wiedergabegeschwindigkeit für Videos.** Strg+Plus und Strg+Minus ändern die Geschwindigkeit in 0,25er-Stufen zwischen 0,25× und 1,75×, Strg+0 setzt auf 1× zurück. Das wirkt im Video-Fenster und im Hauptfenster, solange ein Video offen ist. Die neue Geschwindigkeit wird kurz im Video eingeblendet und steht im Fenstertitel, solange sie nicht 1× ist. Ein Medien-Slot kann die Startgeschwindigkeit wie die Haltepunkte in der Klammerliste mitbringen, z. B. `[0.5x, 5, 1:41]`.
- **Verschlüsselung per EFS.** Unter *Einstellungen → Medienschutz* lassen sich der Medienordner und die Browserdaten (dort landen Grok-Bilder und -Videos als Zwischenspeicher) mit der Windows-Dateiverschlüsselung schützen. Der Schlüssel hängt am Windows-Konto; Wrok bietet direkt an, ihn zu sichern. Nicht verfügbar unter Windows Home.
- **Medienordner öffnen und Medien exportieren.** Im Menü *Werkzeuge* öffnet ein Eintrag den Medienordner, ein weiterer kopiert alle Medien unverschlüsselt in einen frei wählbaren Ordner, etwa für eine Datensicherung.

### Änderungen
- **Medien-Slots nehmen nur noch Dateien aus dem Medienordner an.** Liegt eine Datei woanders, bietet Wrok an, eine Kopie im Medienordner abzulegen, und stellt den Slot darauf um. Das gilt auch für bestehende und importierte Slots beim ersten Abspielen. Links bleiben erlaubt, Strg+Ö öffnet weiterhin Dateien von überall.
- **Zwischengespeicherte Bilder liegen jetzt im Medienordner.** Das letzte Bild und die Anzeigedateien des Medienfensters ziehen von `images` und `view` nach `media\view` um; die alten Ordner werden entfernt.
- **Haupt- und Medienfenster kommen gemeinsam nach vorn.** Wird eines der beiden Fenster aktiviert (Klick, Alt+Tab, Taskleiste), kommt das andere mit nach vorn, ohne ihm den Fokus zu nehmen. Ein angeheftetes Medienfenster bleibt unverändert oben.
- **Das Medienfenster lässt sich nicht mehr minimieren.** Es ist entweder offen oder mit X geschlossen. Zum schnellen Ausblenden dient die Boss-Taste.

### Fixes
- **Videos liefen nach der Boss-Taste hörbar weiter.** Beim Ausblenden pausiert ein laufendes Video jetzt und setzt beim Wiederherstellen an derselben Stelle fort. Ein vorher pausiertes Video bleibt pausiert.

## [1.7.1] - 2026-11-17

### Änderungen
- **Bilder und Videos öffnen sich nicht mehr per Klick.** Ein Klick auf ein Bild oder Video im Chat öffnete zusätzlich das Medienfenster, auch wenn man nur Groks eigene Vorschau öffnen oder schließen wollte. Medien öffnet man jetzt über Strg+Ö oder die Medien-Slots (Strg+1 bis Strg+9).

### Fixes
- **„Letztes Bild" wurde nicht gespeichert.** Nach dem Öffnen eines Bildes (Strg+Ö mit Link oder lokaler Datei) wurde das Bild freigegeben, bevor es als letztes Bild abgelegt war. Strg+Ö ohne Zwischenablage zeigte deshalb ein älteres oder gar kein Bild.

## [1.7.0] - 2026-11-05

### Features
- **Videos-Menü heißt jetzt Medien.** Das Menü enthält Bilder und Videos. Die Datei `videos.json` und bestehende Slots bleiben unverändert.
- **Medien-Slots können auch Bilder.** Ein Slot mit einer Bilddatei oder einem Bild-Link öffnet das Bild im Medienfenster statt als Video.
- **Bilder und Videos in einem Medienfenster.** Ein neues Bild ersetzt den Inhalt des bestehenden Fensters, statt ein eigenes Fenster zu öffnen. Der Bild-Viewer ist im Medienfenster aufgegangen; Zoomen mit `+` / `-` und `0`, Einpassen mit `Strg+F`, Verschieben mit der Maus. Speichern entfällt, weil das Bild bereits lokal im Cache liegt. Anheften mit `Strg+P` funktioniert jetzt auch, wenn der Fokus im Medium liegt.
- **Haltepunkte für Videos.** Hinter die Adresse eines Videos lassen sich Zeiten in eckigen Klammern schreiben, z. B. `https://… [5, 35, 1:41]` (Sekunden oder m:ss). Das Video hält dort an, F11 setzt bis zum nächsten Punkt fort. Ohne Klammern verhält sich das Video wie bisher.
- **Werkzeuge → Gelöschte Chats wiederherstellen** lädt https://grok.com/deleted-conversations im Hauptfenster. Dafür entfallen die Menüpunkte *Bild aus Zwischenablage öffnen* und *Letztes Bild öffnen*. Strg+Ö funktioniert unverändert.

## [1.6.4] - 2026-11-02

### Features
- **Videos mit Ton.** Videos im Video-Fenster starten jetzt mit Ton. Verweigert der Browser das, startet das Video stumm.
- **F11 und F12 steuern das Video.** F11 pausiert, F12 setzt fort, auch wenn das Hauptfenster den Fokus hat. Solange ein Video-Fenster offen ist, sind im Hauptfenster die Browser-Tastenkürzel deaktiviert (z. B. Zoom mit Strg+Plus).
- **Strg+F11 schaltet das Vollbild um, Strg+F12 öffnet die DevTools.** Die F11- und F12-Tasten ohne Strg sind dafür frei.
- **Videos-Menü mit neun Video-Slots.** Links oder lokale Videodateien lassen sich benennen und per Strg+1 bis Strg+9 abspielen, auch aus dem Video-Fenster heraus. Ein neuer Slot ersetzt das laufende Video. Import und Export laufen über eine eigene Datei.
- **Panikschalter.** Strg+Umschalt+Leertaste beendet Wrok sofort, ohne Nachfrage.
- **Makro-Import/-Export im Makro-Menü.** Der Eintrag wandert aus den Einstellungen in das Makro-Menü, das Videos-Menü hat einen entsprechenden Eintrag.

### Intern
- Die Menütexte des Videos-Menüs sind lokalisiert (Deutsch und Englisch).

## [1.6.3] - 2026-09-27

### Fixes
- **Update-Hinweis verschwand nach einem Neustart.** Wurde Wrok innerhalb von 20 Stunden nach dem Fund eines Updates neu gestartet, griff die Tagesdrossel und der Tray-Eintrag fehlte, obwohl das Update noch ausstand. Eine gefundene Version wird jetzt gemerkt und nach dem Neustart ohne erneute Anfrage bei GitHub wieder angezeigt; nach dem Update verwirft Wrok den Hinweis selbst. Auch eine fehlgeschlagene Prüfung (z. B. offline) lässt einen bekannten Hinweis nicht mehr verschwinden.
- **Neue Versionen wurden nur beim Start erkannt.** Läuft Wrok länger durch, prüft es jetzt auch während der Laufzeit, weiterhin höchstens einmal in 20 Stunden (ein stündlicher Timer sieht nur nach, ob die Prüfung fällig ist). Ein bereits angezeigtes Update erzeugt dabei keinen erneuten Ballon.
- **Manuelle Update-Prüfung im Info-Fenster legt jetzt auch den Tray-Eintrag an**, wenn dort ein Update gefunden, aber nicht sofort installiert wurde.

### Intern
- **`publish-release.ps1` prüft vor dem Bauen, ob CHANGELOG.md einen Abschnitt für die zu veröffentlichende Version enthält.** Fehlt er oder ist er leer, bricht ein echtes Release sofort ab (bei `-DryRun` nur eine Warnung). Der bisherige stille Rückfall auf aus Commit-Titeln erzeugte Release-Notizen entfällt.

## [1.6.2] - 2026-09-27

### Features
- **Strg+Ö öffnet jetzt auch lokale Bilder und Videos.** Neben einer kopierten Bildadresse erkennt Strg+Ö eine im Explorer kopierte Datei (`Strg+C`) sowie einen als Text kopierten Pfad (*Als Pfad kopieren*, auch mit Anführungszeichen oder als `file:///`-URI). Bilder (JPG, PNG, BMP, GIF, TIFF, ICO) öffnen im Bild-Viewer, Videos (MP4, M4V, WebM, MOV, OGV) im Video-Player; dafür wird der Ordner der Datei im Player-WebView2 per `SetVirtualHostNameToFolderMapping` eingeblendet. Lokal geöffnete Medien gelten anschließend als „letztes Bild“: Bilder werden wie Grok-Bilder als Kopie zwischengespeichert, Videos werden über ihren Pfad erneut abgespielt. Die Originaldatei wird dabei nie als Cache-Datei eingetragen, sodass *Browserdaten löschen* sie nicht anfasst.

## [1.6.1] - 2026-09-26

### Features
- **Updates direkt aus Wrok installieren.** Ist eine neue Version verfügbar, erscheint ganz oben im Tray-Menü ein fett hervorgehobener Eintrag *Update vX.Y.Z installieren*; auch Klick auf den Update-Ballon und die Schaltfläche im Info-Fenster lösen die Installation aus. Nach Rückfrage lädt Wrok das Setup-Asset des Releases herunter (`UpdateInstaller`), prüft dessen Authenticode-Signatur, startet es mit UAC-Erhöhung und startet sich nach Abschluss der Installation automatisch neu (`Program.RestartApplicationForUpdate`). Enthält ein Release kein Setup-Asset, wird wie bisher die Release-Seite im Browser geöffnet.

## [1.6.0] - 2026-09-25

### Features
- **Dateiverwaltung (grok.com/files) in eigenem Fenster.** Neuer Tray-Eintrag unter *Werkzeuge → Dateien verwalten…* öffnet Groks eigene Dateiübersicht (Uploads und von Grok/Imagine erzeugte Bilder, inkl. Suche, Sortierung und Löschen) in einem separaten Fenster mit eigenem WebView2, das dieselbe `CoreWebView2Environment` wie das Hauptfenster nutzt – kein erneutes Anmelden nötig, der Haupt-Chat bleibt währenddessen unberührt (analog zum bestehenden Video-Player).

### Fixes
- **Einstellungen (Makros, Fenstergröße, Proxy usw.) gingen bei praktisch jedem Neustart verloren, nicht erst bei einem Versionswechsel.** Ursache: Wrok wird als Single-File-Publish gebaut; dadurch liefert .NET für die ausführende Assembly keinen stabilen Pfad mehr, wodurch der Ordner für Benutzereinstellungen bei jedem Start neu und leer angelegt wurde (`%LocalAppData%\...\Wrok_Url_<hash>\...`). Ein eigener `SettingsProvider` (`WrokSettingsProvider`) speichert jetzt stattdessen alle Einstellungen in einer einzigen festen Datei (`%LocalAppData%\Wrok\settings.json`), unabhängig von Version und Startpfad. Der dadurch überflüssig gewordene alte Migrations-Mechanismus (`Settings.Default.Upgrade()` beim ersten Start einer neuen Version) ist entfernt.
- **Installer wartete beim interaktiven Aufruf nur passiv auf das manuelle Schließen einer laufenden Wrok-Instanz**, statt sie selbst zu schließen. Fragt jetzt nach Rückfrage aktiv nach und beendet die laufende Instanz selbst; der stille Hintergrund-Update-Pfad über winget bleibt unverändert.

### Intern
- Fehlende Umlaute in mehreren alten Kommentaren des Setup-Skripts (`InstallScript.iss`) wiederhergestellt.


## [1.4.0] - 2026-09-21

### Changes
- **Makro-Hotkeys neu: Strg+F1/F2/F3 statt Strg+Ziffer, Nummernblock-Modus entfernt.** Der Nummernblock-Modus war die unzuverlässigste Stelle im Makro-System (erzwang NumLock, funktionierte auf Notebooks ohne Nummernblock gar nicht). Ersetzt durch: Strg+F1, Strg+F2 bzw. Strg+F3 öffnen ein Auswahl-Popup mit den zehn Makrotiteln des jeweiligen Profils (fest zugeordnet, unabhängig vom im Tray-Menü angezeigten Profil); eine folgende Ziffer (1-9, 0 für das zehnte Makro) sendet es, Escape oder Fokusverlust bricht ab. Funktioniert identisch auf jeder Tastatur. Die Einstellung „Nummernblock-Modus" sowie die zugehörigen Menüpunkte entfallen ersatzlos. Tray-Menü (Bearbeiten per Rechtsklick, Senden per Linksklick, Profilwechsel für die Bearbeitungsansicht) bleibt unverändert.

### Fixes
- **`NativeInput.TypeText` blockierte kurz den UI-Thread** beim Senden längerer Makros über den Fallback-Tippweg (`Thread.Sleep(2)` pro Zeichen, synchron aufgerufen). Läuft jetzt in `Task.Run`.

### Refactoring
- Vier identische `try { this.CenterToScreen(); } catch { }`-Stellen in `MainForm.cs` zu einer Hilfsmethode `TryCenterToScreen()` zusammengefasst.
- `MainForm.cs` (zuvor 1798 Zeilen) nach Zuständigkeit in `partial class`-Dateien aufgeteilt: `MainForm.Window.cs`, `MainForm.Tray.cs`, `MainForm.Macros.cs`, `MainForm.Settings.cs`, `MainForm.Media.cs`.
- Grok-Kontowechsel-Feature vollständig entfernt (Menü, Sign-in-Automation, `GrokAccountManager`, zugehörige Einstellungen/Ressourcen) – kein wahrgenommener Zusatznutzen gegenüber manueller Anmeldung. Die Passwort-Autosave-Funktion bleibt unverändert bestehen.


## [1.5.0] - 2026-09-23

### Changes
- **Makro-Hotkeys erneut überarbeitet: F1–F10 lösen direkt aus, kein Auswahl-Popup mehr.** Das mit 1.4.0 eingeführte Strg+F1/F2/F3-Auswahl-Popup (`MacroPickerForm`) entfällt wieder. Stattdessen: F1 bis F10 (ohne Zusatztaste) feuern sofort die zehn Makros des aktiven Profils, ohne Zwischenschritt. Strg+F5 lädt die Seite neu. Strg+Umschalt+F1/F2/F3 wechselt das aktive Profil, bestätigt durch einen kurzen Balloon-Tip im Infobereich. F11 (Vollbild) und F12 (Entwicklerwerkzeuge) bleiben davon unberührt. Das gesamte Schema ist über eine neue Checkbox im Tray-Menü („F-Tasten für Makros (F1-F10)") aktivierbar, standardmäßig aus, und wirkt nur, solange Wrok den Tastaturfokus hat.
- **Technischer Hintergrund:** Die WinForms-Wrapper-Klasse von WebView2 macht `CoreWebView2Controller.AcceleratorKeyPressed` in keiner SDK-Version öffentlich zugänglich, und `ProcessCmdKey` erreicht F-Tasten nachweislich nicht, solange das WebView2-Control selbst den Fokus hat. Gelöst über `CoreWebView2.Settings.AreBrowserAcceleratorKeysEnabled = false` (nur bei aktiver Checkbox) zusammen mit einem `keydown`-Listener im injizierten JS-Helfer (`WrokHelper.js`), der die Tasten per `postMessage` an den Host weiterreicht. F11/F12 werden dabei ebenfalls im JS manuell nachgebildet (Fullscreen-API bzw. Anstoßen von `OpenDevToolsWindow()` im Host), da Chromiums eigene Behandlung dieser Tasten mit abgeschaltet wird, sobald die Checkbox aktiv ist.

## [1.5.1] - 2026-09-24

### Fixes
- **Offline-Meldung zeigte Umlaute als Steuerzeichen statt lesbarer Zeichen.** In `WebViewManager.cs` war Text an mehreren Stellen doppelt falsch kodiert (UTF-8, versehentlich als Latin-1 gelesen und erneut als UTF-8 gespeichert) – u. a. in der Meldung „Bitte überprüfen Sie Ihre Internetverbindung…". Betraf ausschließlich diese eine Datei; korrigiert.
- **Zweitinstanz-Aktivierung broadcastete die echte Windows-Systemnachricht `WM_SHOWWINDOW`** an alle laufenden Programme (`HWND_BROADCAST`) statt nur an Wrok selbst – andere Anwendungen mit eigener `WM_SHOWWINDOW`-Behandlung konnten das fälschlich als echten Sichtbarkeits-Wechsel interpretieren. Läuft jetzt über eine eigene, per `RegisterWindowMessage` registrierte private Nachricht.
- **Mögliches Wettrennen beim Start zwischen Proxy-Initialisierung und erster Seitennavigation.** `LoadUrlAsync` konnte parallel zur (ggf. proxy-konfigurierten) `CoreWebView2`-Umgebungserstellung einen zweiten, konkurrierenden `EnsureCoreWebView2Async`-Aufruf mit abweichenden Parametern auslösen. Wartet jetzt auf denselben Initialisierungs-Task.
- **Internetverbindungs-Prüfung nutzte eine reine HTTP-URL**, die in einem unsicheren Netz gefälscht werden könnte. Auf HTTPS umgestellt.
- **Fehlschlag der Chef-Taste-Registrierung (Strg+Leertaste) blieb bisher nur im Log sichtbar.** Zeigt jetzt einmal pro Programmlauf einen Warnhinweis im Infobereich.
- **Makro-Text konnte nach einem Minimieren/Wiederherstellen unbemerkt verloren gehen**, wenn der NativeInput-Fallback in der kurzen Lücke zwischen Fensterhandle-Zerstörung und -Neuerzeugung ausgelöst wurde. Wartet jetzt kurz auf die Wiederherstellung, statt sofort stillschweigend aufzugeben.
- **Hilfetext im Info-Dialog beschrieb noch das alte Strg+F1/F2/F3-Auswahl-Popup** statt des aktuellen F1–F10-Direktschemas. Korrigiert (DE + EN).

### Intern
- Bild-Klick-Erkennung in `WrokHelper.js` läuft nur noch im Top-Frame (nicht in eingebetteten iframes) und schließt interaktive Elemente (Buttons, Links, Formularfelder) von der Hintergrundbild-Heuristik aus.
- `SendTextAsync`/`TryClickSendButtonAsync` nutzen jetzt einen gemeinsamen Skript-Ausführung-Helfer statt dupliziertem Try/Catch/Log-Code.
- Log-Rotation begrenzt jetzt die Anzahl aufbewahrter Archiv-Logs (zuvor unbegrenztes Wachstum).
- Tote Resource-Einträge (`MacroPickerRow`, `MacroPickerEmptyRow`) aus dem abgelösten Makro-Popup-Ansatz entfernt.


## [1.3.2] - 2026-09-16

### Features
- **Neue Makro-Variable `{day}`:** voller Wochentagsname, fest auf Deutsch (z. B. „Montag"), unabhängig von der Systemsprache.

### Fixes
- **Strg+Ö öffnete nichts.** `Keys.Oem1` ist auf der deutschen Tastatur tatsächlich die Ü-Taste, nicht Ö (verifiziert über die vom Tastaturtreiber generierte Scancode-Tabelle). Die Registrierung lief deshalb fehlerfrei durch, reagierte aber nie auf das tatsächlich gedrückte Strg+Ö. Jetzt korrekt auf `Keys.Oem3` registriert.
- **Makrotext wurde manchmal nicht ins Grok-Chatfeld eingetragen**, u. a. bei Strg+Ziffer-Makros auf manchen Geräten. Ursache: `ConfigureAwait(false)` an mehreren Stellen im WebView-Zugriff ließ den Code nach einem `await` auf einem beliebigen Hintergrund-Thread weiterlaufen statt auf dem UI-Thread – `CoreWebView2` darf aber nur vom UI-Thread aus angesprochen werden. Entfernt; zusätzliches Logging im Fallback-Pfad ergänzt.
- **Cookie-Einwilligung musste bei jedem Kontowechsel neu bestätigt werden.** Der Kontowechsel löscht die Sitzungscookies für grok.com und accounts.x.ai, was auch das Cookie-Einwilligungs-Cookie mitlöschte. Wird jetzt automatisch weggeklickt („Alle ablehnen") – auf der Anmeldeseite und nach der Rückkehr zu grok.com nach erfolgreichem Login.
- **Automatischer Login klickte „Anmelden" mitunter zu früh.** Der Button ist während der laufenden Cloudflare-Prüfung nicht deaktiviert; es wird jetzt zusätzlich auf das von Cloudflare selbst befüllte Ergebnisfeld gewartet. Der Sign-in-Flow läuft zudem über von C# aus wiederholte Einzelschritte statt verschachtelter JavaScript-Timer, robuster gegenüber Seitennavigationen zwischen E-Mail- und Passwort-Schritt.
- **Fehler beim Öffnen eines Bildes aus der Zwischenablage (Strg+Ö) konnten spurlos verschwinden.** Ein fehlender `catch`-Block ließ Ausnahmen in der „fire-and-forget" aufgerufenen Methode ohne jede Rückmeldung verpuffen. Wird jetzt geloggt und gemeldet.


## [1.3.1] - 2026-07-31

### Features
- **Update-Hinweis.** Wrok sieht beim Start (höchstens einmal täglich) auf GitHub nach, ob eine neuere Version vorliegt, und zeigt dann einen Tray-Ballon sowie einen Menüeintrag, der die Release-Seite öffnet. Es wird nichts heruntergeladen oder ausgeführt – die Aktualisierung selbst läuft weiter über WinGet bzw. den signierten Installer. Abschaltbar unter *Einstellungen → App → Nach Updates suchen* (standardmäßig an); der Menüeintrag weist darauf hin, dass dabei GitHub kontaktiert wird.

### Fixes
- **Sauberes Beenden bei Abmeldung, Herunterfahren und Update.** Das Fenster-X minimiert wie gewohnt in den Infobereich, ein echtes Sitzungsende beendet Wrok dagegen jetzt wirklich. Zuvor konnte die laufende Instanz die Programmdatei festhalten und so ein stilles Upgrade über WinGet behindern. Erkannt wird das über `WM_QUERYENDSESSION`, das jedem Schließen vorausgeht – unabhängig davon, wie der Installer die Anwendung schließt.


## [1.3.0] - 2026-07-31

### Features
- **Optionaler Nummernblock-Modus – alle Profile gleichzeitig, einhändig.** Zusätzlich zu den gewohnten `Strg+1`…`Strg+0` des aktiven Profils lassen sich die ersten fünf Makros **jedes** Profils ohne Zusatztaste über den Nummernblock auslösen: Profil 1 auf `Num0`–`Num4`, Profil 2 auf `Num5`–`Num9`, Profil 3 auf `/ * - + ,`. So sind erstmals alle drei Profile gleichzeitig per Hotkey erreichbar, ohne umzuschalten. Der Modus ist unter *Einstellungen → App* umschaltbar und standardmäßig aus, da die Numpad-Tasten dann systemweit belegt sind. Die klassische Strg-Belegung bleibt unverändert und funktioniert auf jeder Tastatur – auch ohne Nummernblock.
- **Grok-Konten-Verwaltung.** Mehrere Grok-Konten lassen sich mit Bezeichnung und E-Mail hinterlegen (*Einstellungen → Grok-Konten*). Ein Klick wechselt: Wrok löscht die Sitzungs-Cookies von grok.com und accounts.x.ai, ruft die Anmeldeseite auf und trägt die E-Mail automatisch ein. **Kein Passwort wird gespeichert** – das bleibt beim Chromium-eigenen Passwort-Manager oder der manuellen Eingabe.
- **Proxy-Unterstützung.** Adresse, Ausnahmeliste und optionale Anmeldung mit Benutzername und Passwort (*Einstellungen → App*). Das Passwort wird mit der Windows-DPAPI verschlüsselt abgelegt – nie im Klartext – und nur an genau den konfigurierten Proxy-Host herausgegeben, nicht an andere Anmeldeabfragen. Eine Änderung greift nach einem Neustart, den Wrok auf Wunsch selbst auslöst.
- **Passwort-Speichern umschaltbar.** Der Chromium-Passwort-Manager lässt sich über einen Menüpunkt ein- und ausschalten.

### Fixes
- **Bild-aus-Zwischenablage-Kürzel geändert** von `Strg+Shift+P` auf `Strg+Ö`, um Konflikte mit gängigen Web-Editor-Kürzeln zu vermeiden.
- **Einstellungen überstehen ein Versionsupdate.** Beim ersten Start einer neuen Fassung werden die gespeicherten Einstellungen übernommen, statt auf Standardwerte zurückzufallen.

### Intern
- **Sauberer Neustart** (`Program.RestartApplication`): Der Einzelinstanz-Mutex wird zuerst freigegeben, dann die neue Instanz gestartet – sonst blockierte die alte den Start der neuen.
- Grok-Konten und Numpad-Zuordnung als eigene, schlanke Manager (`GrokAccountManager`), Persistenz als JSON in den Settings – dasselbe Muster wie bei den Makros.


## [1.2.0] - 2026-07-19

### Features
- **„Daten löschen" statt „Cache löschen".** Der Eintrag unter *Werkzeuge* räumt jetzt auch die Spuren weg, die Wrok außerhalb des Browserprofils hinterlässt: `Alles löschen` entfernt zusätzlich das zuletzt geöffnete Bild (`%LOCALAPPDATA%\Wrok\images\last-image.png`) samt gespeicherter Quell-URL. Optional — standardmäßig abgewählt — lassen sich auch alle Makroprofile leeren. Die Erfolgsmeldung benennt jetzt ausdrücklich, was **erhalten** bleibt.
- **Makro-Menü zeigt das aktive Profil.** Statt eines Untermenüs „Profile" steht der Name des aktiven Profils als erster Eintrag und klappt zu den übrigen auf. Umbenennen und Zurücksetzen liegen darin und heißen jetzt *Aktives Profil umbenennen* bzw. *… zurücksetzen*.

### Fixes
- **Boss-Taste ließ das Medienfenster stehen.** `MinimizeToTray()` betraf nur das Hauptfenster — der Bild- und Videobetrachter ist ein eigenständiges Top-Level-Fenster und blieb sichtbar, angeheftet sogar über allem anderen. Er wird jetzt mit ausgeblendet und beim Reaktivieren samt Anheftung wiederhergestellt. Betrifft ebenso die Inaktivitäts-Automatik und das Schließen über das Fenster-X, die denselben Weg nehmen.
- **Inaktivitäts-Zeitgeber löste bei geöffnetem Bild nie aus.** Es genügte, dass der Mauszeiger *irgendwo* im Fenster lag. Da die Nebeneinander-Anordnung Bild und Wrok über die gesamte Arbeitsfläche legt, galt fast jede Zeigerposition als Aktivität. Gewertet wird jetzt nur noch ein *bewegter* Zeiger; der Zweig „Wrok hat den Fokus" ist entfallen, da ein Programm im Vordergrund gerade kein Beleg dafür ist, dass jemand davorsitzt. Ein Zeiger über dem Medienfenster zählt weiterhin als Aufmerksamkeit.
- **Offline-Grafik auf dunklem Grund.** `nonet.png` war schwarzes Motiv mit gegen Weiß gerechneten Kanten und zerfiel auf dem `#202020`-Hintergrund der Offline-Seite zu einem hellen Saum. Neu als weißes Motiv mit aus der Helligkeit abgeleitetem Alphakanal — dadurch auf jedem Hintergrund saubere Kanten.

### Intern
- **MainForm entflochten:** `Dialogs`, `ThemeManager` und `InactivityWatcher` in eigene Dateien ausgelagert, MainForm von 1861 auf rund 1330 Zeilen verkleinert.
- Verbleibende hartkodierte Zeichenketten in die Ressourcen überführt; beide Sprachdateien decken sich (143 Einträge).


## [1.1.0] - 2026-07-19

### Features
- **Makro-Profile:** Drei benennbare Sätze zu je zehn Makros. Im Tray unter *Makros → Profile*: Linksklick wechselt, Rechtsklick benennt um — dasselbe Muster wie bei den Makros selbst. Der Wechsel tauscht die komplette Hotkey-Belegung aus, praktisch für verschiedene Figuren oder Szenarien. Bestehende Makros wandern automatisch nach Profil 1.
- **Profilbewusster Import/Export:** Exportiert wird wahlweise nur das aktive Profil oder alle Profile samt Namen; der Dateiname nennt das jeweilige Profil. Beim Import wird die Datei zuerst untersucht: Enthält sie alle Profile, folgt eine Rückfrage vor dem Ersetzen; enthält sie eine einzelne Makroliste, wird das Zielprofil abgefragt (vorausgewählt ist das aktive). Ungültige Dateien werden erkannt, bevor irgendetwas verändert wird. Exportdateien früherer Versionen bleiben lesbar.
- **Mehrzeilige `{input}`-Eingabe:** Der Abfragedialog ist jetzt mehrzeilig und in der Größe veränderbar. Enter erzeugt einen Zeilenumbruch, **Strg+Enter** sendet, Esc bricht ab — für längere Erzählpassagen im Rollenspiel.

### Fixes
- **Header-Manipulation auf Dokument-Anfragen beschränkt.** Bisher wurden `Accept`, `Sec-Fetch-Dest: document` und `Sec-Fetch-Mode: navigate` auf *jede* Anfrage gesetzt — auch auf Bilder, API-Aufrufe und Datei-Uploads, für die diese Werte falsch sind. Zusätzlich entfallen `Accept-Encoding` und `Sec-Fetch-Site`, die Chromium selbst korrekt bestimmt. Nebeneffekt: kein Sprung mehr in verwalteten Code bei jeder einzelnen Anfrage.
- **Desktopsymbol wurde nicht angelegt.** Der `[Tasks]`-Eintrag war nicht mit dem `[Icons]`-Eintrag verknüpft, und `Flags: unchecked` hätte bei stiller Installation über WinGet ohnehin verhindert, dass das Symbol entsteht. Der Task ist jetzt verdrahtet und standardmäßig aktiv.
- Setup-Skript: Publish-Pfad korrigiert (`bin\x64\Release\publish`), dazu Prüfungen gegen fehlende oder versionsfremde Publish-Ausgaben — zuvor konnte stillschweigend ein veraltetes Binary eingepackt werden.
- Installer wird jetzt nach dem *Veröffentlichen* gebaut statt nach dem *Erstellen*.


## [1.0.0] - 2026-07-18

### Features
- Cache löschen mit Auswahl: **Nur Cache** (Cookies/Login bleiben erhalten) oder **Alles** (inkl. Cookies/Login). Dialog nutzt die vorhandenen Resource-Strings.
- **Autostart mit Windows**: umschaltbarer Tray-Eintrag (HKCU\…\Run, kein Admin-Recht nötig); Status wird gegen den aktuellen Programmpfad geprüft.

### Features
- **Video-Wiedergabe im Endlos-Loop.** Klick auf ein Video in Grok (oder `Strg+Shift+P` mit kopierter Video-Adresse) öffnet es in einem eigenen Fenster, links auf voller Bildschirmhöhe wie Bilder. Umgesetzt mit einem zweiten WebView2, das dieselbe `CoreWebView2Environment` — und damit dieselbe Login-Session — nutzt; das Video wird direkt gestreamt statt heruntergeladen. Start stumm (Autoplay-Sperre) mit Bedienelementen zum Aufdrehen; `Esc` schließt, `Strg+P` heftet an.
  - Die Player-Seite wird über `WebResourceRequested` unter einer `grok.com`-URL ausgeliefert, damit das Dokument den richtigen Ursprung hat und SameSite-Cookies greifen.
  - Typerkennung: beim Klick über das DOM (`<video>` vs. `<img>`), beim Zwischenablage-Weg über einen Content-Type-Probe-Request — Grok-URLs haben keine Dateiendung.
  - Bild und Video teilen sich einen Medien-Slot: es ist immer höchstens ein Medienfenster offen, und „Letztes Medium" holt zurück, was zuletzt lief.
- **Nebeneinander-Anordnung:** Ein geöffnetes Bild wird links auf volle Bildschirmhöhe skaliert, Wrok füllt automatisch den Rest rechts daneben. Es gibt immer höchstens ein Viewer-Fenster — ein neues Bild ersetzt das bisherige. Wrok bleibt nach dem Schließen in der Anordnung stehen, sodass das nächste Bild ohne Sprung aufgeht; die in den Settings gespeicherte Fenstergröße bleibt davon unberührt. Die Bildbreite ist auf 60 % der Bildschirmbreite gedeckelt, damit für Wrok genug Platz bleibt.
- **Tray-Menü neu strukturiert** — von 21 auf 8 Einträge auf oberster Ebene:
  - *Einstellungen → App*: Inaktivität, Makros Import/Export, Mit Windows starten
  - *Einstellungen → Grok*: öffnet Groks eigene Einstellungsseite
  - *Werkzeuge*: Rate Limits, Bild aus Zwischenablage öffnen, Letztes Bild öffnen, Cache löschen
  - Makros bleiben auf oberster Ebene (meistgenutzte Funktion)
- Hartkodierte deutsche Menütexte bei Makro-Import/Export durch die bereits vorhandenen Ressourcen ersetzt.
- **Tray-Eintrag „Bild aus Zwischenablage öffnen…"**: nimmt eine per Rechtsklick → „Bildadresse kopieren" kopierte URL, zeigt sie zum Bestätigen/Bearbeiten an und öffnet sie im Viewer. Erlaubt das Öffnen von Bildern unabhängig von der Klick-Erkennung.
- **Bild-Viewer ist jetzt ein eigenständiges Fenster** (kein Owner-Fenster mehr, `ShowInTaskbar`): alt-tabbar und hinter das Hauptfenster legbar, sodass während der Bildanzeige weiter Text eingegeben werden kann.
- **Globaler Hotkey `Strg+Shift+P`** öffnet ein Bild aus der Zwischenablage — ohne Rückfrage, direkt aus der kopierten URL.
- **„Letztes Bild öffnen"**: Das zuletzt angezeigte Bild wird beim Öffnen lokal unter `%LOCALAPPDATA%\Wrok\images\last-image.png` abgelegt (immer dieselbe Datei) und steht nach jedem Neustart sofort wieder zur Verfügung — ohne Netzwerk, Session oder gültige URL.
- **Viewer ohne Toolbar**: geschlossen wird über das X der Titelleiste. Funktionen liegen auf Tastenkürzeln (`Esc` schließen, `+`/`-` und Mausrad zoomen, `Strg+F` einpassen, `Strg+S` speichern, `Strg+P` anheften).
- **Fenster öffnet in Bildgröße** (auf 90 % des Arbeitsbereichs begrenzt) und ist frei skalierbar; die Fenstergröße skaliert das Bild mit. Titelleiste zeigt die Auflösung, bei aktivem Anheften zusätzlich 📌.

### Fixes
- **Bild-Viewer öffnete sich nie.** `CoreWebView2.ExecuteScriptAsync` löst keine Promises auf – die `async`-IIFE lieferte wörtlich `{}` statt Base64, was in `Convert.FromBase64String` als `FormatException` endete. Asynchrone JS-Ergebnisse laufen jetzt über eine Token-basierte `postMessage`-Brücke (`wrokResult:<token>:<payload>`).
- **Rate-Limit-Anzeige lieferte nie Daten** – gleiche Promise-Ursache, ebenfalls auf die Brücke umgestellt. Doppeltes JSON-Unquoting entfällt; Modellnamen sind jetzt Konstanten.
- Base64-Konvertierung großer Bilder erfolgt blockweise statt Zeichen für Zeichen.
- **Bild-Viewer: sporadische GDI+-Fehler behoben.** Das Bitmap wurde aus einem `MemoryStream` erzeugt, der bereits geschlossen war, wenn das Bild später auf dem UI-Thread gezeichnet wurde. Die Pixeldaten werden jetzt in ein eigenständiges Bitmap kopiert.
- **Mausrad-Zoom im Bild-Viewer funktioniert.** `WM_MOUSEWHEEL` geht nur an das fokussierte Control; die `PictureBox` war nicht fokussierbar. Sie ist jetzt selektierbar und holt sich den Fokus, sobald der Zeiger über dem Bild ist.
- **{input}-Dialog erscheint zuverlässig im Vordergrund**, auch wenn das Makro per globalem Hotkey bei minimiertem/hintergründigem Wrok ausgelöst wird (TopMost + Aktivierung, ohne Owner bei unsichtbarem Hauptfenster).

### Docs
- Boss-Taste in README, Changelog und Hilfe-Ressourcen einheitlich auf **Ctrl+Space** korrigiert (entspricht dem tatsächlich registrierten Hotkey; vorher fälschlich als Ctrl+Shift+Space bzw. Ctrl+Tab dokumentiert).

## [0.9.0] - 2025-12-28

### Highlights
- Simplified macros UX: 6 fixed macros (Macro 1…Macro 6).
  - Left-click: send text
  - Left-click + modifier (Alt/Ctrl): send text + Enter
  - Right-click: edit macro (persisted to settings)
- Improved WebView2 text injection robustness and fallbacks.
- Re-introduced global toggle hotkey (Ctrl+Space) for minimize/reactivate.

### Features
- Ensure `Properties.Settings.Default.Macros` contains six entries on startup.
- Inject `__wrokSend` helper into new and already-loaded documents.
- Targeted submit-button click fallback when Enter is requested.

### Fixes
- First-send failure fixed by injecting helper into current document.
- Restored visibility of the 6th macro item in the tray menu.
- Added JS retry + InputSimulator fallback for reliable text + Enter delivery.
- Separated hotkey handling: toggle hotkey vs macro hotkeys.

### Breaking changes / UX
- Removed per-macro subitems (Send, Send+Enter, New Macro).
- Double-click behavior removed (use modifier+click instead). Update docs/user notes.

### QA / Manual test steps
1. Open tray → Macros shows 6 items.
2. Left-click a macro → text inserted into active WebView2 input.
3. Left-click + Alt/Ctrl → text + submit.
4. Right-click macro → edit dialog; changes persist.
5. Press Ctrl+Space → app toggles minimize/reactivate.
6. Press Ctrl+1..Ctrl+5 and Ctrl+^ → corresponding macro sent.

### Rollback
- Revert changes to `RefreshMacrosMenu`, `InitializeMacrosMenu`, `SendTextToWebViewAsync`, `OnHandleCreated`, and `WndProc` to restore previous behavior.

### Suggested commit messages
- `feat(macros): simplify to 6 fixed macros and edit on right-click`
- `fix(webview): inject helper into existing doc and harden SendTextToWebViewAsync`
- `fix(hotkeys): register Ctrl+Space toggle and separate WndProc handling`