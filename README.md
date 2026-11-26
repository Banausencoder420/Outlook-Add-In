# KI-Mailassistent für Outlook

Ein Outlook-Add-in, das eine Seitenleiste mit KI-Funktionen (Claude von Anthropic) öffnet.

**Beim Lesen einer E-Mail:** zusammenfassen, Aufgaben und Fristen herausziehen, übersetzen, Antwort aus Stichpunkten entwerfen (öffnet sich direkt als Antwortfenster).

**Beim Verfassen:** Rechtschreibung und Stil verbessern, umformulieren (freundlicher, förmlicher, kürzer …), übersetzen, E-Mail aus Stichpunkten schreiben. Ist Text markiert, wird nur die Markierung bearbeitet und ersetzt.

## Voraussetzungen

- Klassisches Outlook für Windows (Microsoft 365 oder Outlook 2021/2024) mit Exchange- oder Microsoft-365-Postfach
- [Node.js](https://nodejs.org) (LTS-Version) für den lokalen Testserver
- Ein API-Schlüssel von Anthropic: <https://console.anthropic.com> → API Keys (die Nutzung wird pro Anfrage abgerechnet)

## Schritt 1: Testserver starten

Im Projektordner eine Eingabeaufforderung oder PowerShell öffnen:

```
npm install
npm start
```

Beim ersten Start wird ein lokales Entwicklerzertifikat erstellt. Windows fragt, ob du ihm vertrauen willst – mit **Ja** bestätigen. Das Fenster offen lassen, solange du das Add-in nutzt.

Test: <https://localhost:3000/src/taskpane.html> muss im Browser ohne Zertifikatswarnung laden.

## Schritt 2: Add-in in Outlook laden (Sideloading)

1. Im Browser <https://aka.ms/olksideload> öffnen und mit dem Outlook-Konto anmelden.
2. **Meine Add-Ins** → ganz unten **Benutzerdefinierte Add-Ins** → **Benutzerdefiniertes Add-In hinzufügen** → **Aus Datei hinzufügen …**
3. `manifest.xml` aus diesem Ordner auswählen und bestätigen.
4. Outlook neu starten.

Danach erscheint in der Menüleiste (beim Lesen und beim Verfassen) der Button **KI-Assistent**. Je nach Menüband-Ansicht steckt er unter **Apps** bzw. „…“.

## Schritt 3: Einrichten

In der Seitenleiste auf **Einstellungen** klicken, den API-Schlüssel eintragen, optional Name für die Grußformel und Stilhinweise (z. B. Firmenkontext) angeben und speichern. Über die Stecknadel oben rechts lässt sich die Seitenleiste anheften, dann folgt sie der jeweils ausgewählten Mail.

## Anpassen

- **Funktionen und Prompts:** alles in `src/taskpane.js` im Objekt `ACTIONS`. Jede Aktion hat einen Titel, einen Statustext und eine `build()`-Funktion, die System-Prompt und Nutzertext zusammenbaut. Neue Aktion = neuer Eintrag dort plus ein Button mit passendem `data-action` in `src/taskpane.html`.
- **Modelle:** Auswahlliste in `src/taskpane.html` (`setModel`).
- **Aussehen:** Farben ganz oben in `src/taskpane.css`.

Nach Änderungen an HTML/JS/CSS reicht es, die Seitenleiste zu schließen und neu zu öffnen. Nach Änderungen an `manifest.xml` das Add-in entfernen und neu hinzufügen.

## Für das ganze Team bereitstellen

Der Testserver läuft nur auf deinem eigenen Rechner. Für den Einsatz im Team:

1. Die Ordner `src` und `assets` auf einen HTTPS-Webserver legen (z. B. Azure Static Web Apps, interner Webserver, GitHub Pages).
2. In `manifest.xml` alle Vorkommen von `https://localhost:3000` durch die neue Adresse ersetzen.
3. Das Manifest von einem Administrator im **Microsoft 365 Admin Center** unter **Einstellungen → Integrierte Apps → Benutzerdefinierte Apps hochladen** verteilen lassen.

## Datenschutz und Sicherheit – bitte lesen

- Der Inhalt der bearbeiteten E-Mail wird zur Verarbeitung an die Anthropic-API gesendet. Klärt vor dem Einsatz im Unternehmen, ob das mit euren Datenschutzvorgaben (DSGVO, Kundenverträge, Geheimhaltung) vereinbar ist. Anthropic bietet für API-Kunden eine Datenverarbeitungsvereinbarung (DPA) an.
- Der API-Schlüssel wird in den Add-in-Einstellungen deines Postfachs gespeichert und direkt aus der Seitenleiste verwendet. Das ist für die Nutzung durch einzelne Personen mit eigenem Schlüssel in Ordnung. Soll das ganze Team einen gemeinsamen Schlüssel nutzen, gehört der Schlüssel auf einen kleinen eigenen Server (Proxy), der die Anfragen weiterleitet – dann sieht ihn niemand im Klartext.
- Die KI erfindet in Antworten keine Termine oder Preise, sondern setzt Platzhalter wie `[Datum]`. Entwürfe trotzdem immer vor dem Senden lesen.

## Fehlerbehebung

| Problem | Lösung |
|---|---|
| Seitenleiste bleibt leer oder zeigt Zertifikatsfehler | Läuft `npm start`? Lädt die Test-URL im Browser ohne Warnung? Sonst `npm run certs:uninstall` und `npm start` erneut. |
| Button erscheint nicht | Outlook komplett neu starten; im Menüband unter „Apps“ bzw. „…“ nachsehen. In manchen Firmen ist das Hinzufügen eigener Add-ins per Richtlinie gesperrt – dann IT fragen. |
| „Keine Verbindung zur KI“ | Firewall/Proxy muss `api.anthropic.com` erlauben. |
| „API-Schlüssel ist ungültig“ | Schlüssel in der Anthropic Console prüfen und neu eintragen. |
| „Modell wurde nicht gefunden“ | In den Einstellungen ein anderes Modell wählen bzw. die Modellnamen in `taskpane.html` aktualisieren (aktuelle Namen: <https://docs.claude.com/en/docs/about-claude/models>). |
