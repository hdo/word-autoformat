# Absatzformat prüfen – Word-Add-In

Seitenleiste für Word, die den Fließtext eines Dokuments auf eine Formatkonvention prüft
(Standard: **Arial, 11 pt, Blocksatz, Zeilenabstand 1,15**), Abweichungen je Kapitel auflistet und sie einzeln oder gesammelt korrigiert.

Läuft in Word für Mac, Word für Windows und Word im Web (Office.js, WordApi 1.3).

## Was geprüft wird

| Absatzart | Schriftart & Größe | Zeilenabstand | Ausrichtung |
|---|---|---|---|
| Fließtext | ✓ | ✓ | ✓ |
| Aufzählungen | ✓ | ✓ | nur wenn in den Einstellungen aktiviert |
| Überschriften, Titel, Inhaltsverzeichnis, Tabellen, Kopf-/Fußzeilen, leere Absätze | – | – | – |

„Fließtext“ ist ein Absatz, der mit einem Satzzeichen endet und mindestens 4 Wörter hat, oder der länger als 80 Zeichen ist.
Kurze Zeilen wie Anschrift, Datum, „Freundliche Grüße“ oder Ankreuzfelder werden dadurch übersprungen.
Falls doch einmal etwas Unerwünschtes auftaucht: **Ignorieren** klicken.

## Bedienung

1. **Start › Absatzformat prüfen** öffnet die Seitenleiste, **Dokument prüfen** startet die Prüfung.
2. Die Abweichungen werden **je Kapitel bzw. Unterkapitel** (nächste Überschrift 1–9 davor) zusammengefasst,
   mit Übersicht (z. B. „10,5 pt (3×)“). Text vor der ersten Überschrift steht unter „Vor dem ersten Kapitel“.
3. Pro Kapitel: **Anzeigen** markiert die betroffenen Absätze im Dokument, **Kapitel korrigieren** korrigiert alle,
   **Ignorieren** blendet das Kapitel aus. Über „n Absätze“ lassen sich die einzelnen Absätze aufklappen und einzeln korrigieren.
4. **Alle korrigieren** korrigiert sämtliche Abweichungen. Nach jeder Korrektur wird automatisch neu geprüft.

Beim Korrigieren werden nur Schriftart, Größe, Zeilenabstand und Ausrichtung gesetzt – fett, kursiv, unterstrichen und Farben bleiben erhalten.
Ignorierte Absätze bleiben bis zum Schließen der Seitenleiste ausgeblendet, auch nach erneuter Prüfung.

### Einstellungen

Schriftart, Größe, Ausrichtung und Zeilenabstand sind in der Seitenleiste unter **Einstellungen** änderbar;
optional kann auch die Ausrichtung von Aufzählungen geprüft werden. Die Werte werden pro Rechner bzw. Browser gespeichert.

Der Zeilenabstand wird als Vielfaches angegeben (1 = einfach, 1,15, 1,5, 2 = doppelt).
Word liefert ihn in Punkt; 12 pt entsprechen dem einfachen Abstand. Ein fester Abstand wie „Genau 14 pt“ zählt als Abweichung.

## Einrichtung (einmalig, Word für Mac)

Voraussetzung: Node.js (`brew install node`).

```bash
npm install          # Entwicklungswerkzeuge
npm run certs        # HTTPS-Zertifikat für localhost erzeugen (1 Jahr gültig, fragt nach dem Mac-Passwort)
npm run sideload     # Manifest in Word registrieren
```

## Starten und Beenden

```bash
npm start            # Server auf https://localhost:3000 – muss laufen, solange das Add-In benutzt wird
```

Dann Word komplett beenden (⌘Q) und neu starten → Dokument öffnen → **Start › Absatzformat prüfen**.
Falls der Button fehlt: **Einfügen › Add-Ins › Meine Add-Ins** (Entwickler-Add-Ins).

Beenden: im Terminal `Ctrl+C`.

### Wenn die Seitenleiste leer bleibt oder einen Fehler zeigt

- Läuft der Server (`npm start`)?
- Ist das Zertifikat abgelaufen? Prüfen mit
  `openssl x509 -enddate -noout -in ~/.office-addin-dev-certs/localhost.crt` – erneuern mit `npm run certs`, danach Word neu starten.

## Word im Web

Dokument in Word im Web öffnen → **Einfügen › Add-Ins › Meine Add-Ins › Mein Add-In hochladen** → `manifest.xml` wählen.
Mit `localhost` im Manifest funktioniert das nur im Browser auf diesem Mac und nur bei laufendem Server.

## Andere Rechner (privat)

Damit kein lokaler Server nötig ist, müssen `src/` und `assets/` auf einem HTTPS-Webserver liegen
(z. B. GitHub Pages, Netlify, Cloudflare Pages) und `https://localhost:3000` im `manifest.xml` durch diese Adresse ersetzt werden.
Auf jedem Mac wird dann nur noch das Manifest nach
`~/Library/Containers/com.microsoft.Word/Data/Documents/wef/` kopiert und Word neu gestartet.

Dokumentinhalte verlassen dabei nicht den Rechner – vom Server werden nur die Programmdateien der Seitenleiste geladen.

## Datenschutz

Der Ordner `example/` enthält echte Berichte mit personenbezogenen Daten. Er ist per `.gitignore`
vom Repository ausgeschlossen und darf **nie** veröffentlicht oder hochgeladen werden.
Testdaten in `test/` sind frei erfunden.

## Struktur

- `manifest.xml` – Add-In-Definition (Button im Menüband „Start“)
- `src/checker.js` – Prüfregeln und Kapitelzuordnung (ohne Word-Abhängigkeit, getestet)
- `src/taskpane.*` – Seitenleiste
- `assets/` – Icons
- `server.js` – lokaler HTTPS-Server
- `scripts/sideload-mac.sh` – registriert das Manifest in Word für Mac
- `test/` – Tests der Prüfregeln: `npm test`
