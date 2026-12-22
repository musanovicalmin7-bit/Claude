# Digitaler Wochenrapport

Ersetzt das handschriftliche Wochenrapport-Formular (EIT.swiss 631) durch eine
zentrale, digitale Erfassung. Ziel: Die ~10 Stunden manuelles Abtippen in das
Zeiterfassungssystem (Messerli) entfallen.

## Wie es funktioniert

- **40 Mitarbeiter** öffnen **einen Link** (ein Google-Web-Formular).
- Jeder wählt seinen Namen, die Woche und erfasst pro Zeile eine **Auftragsnummer**
  (mit Sofort-Vorschlägen beim Tippen) und die Stunden pro Tag.
- Mit **„Woche absenden"** landen alle Eingaben **zentral** in einem Google Sheet.
- Die Administration exportiert aus dem Sheet **eine CSV-Datei** für den Messerli-Import.

Alles läuft parallel; ein Lock verhindert Konflikte beim gleichzeitigen Absenden.
Vor dem Absenden werden Eingaben lokal als Entwurf zwischengespeichert, damit nichts
verloren geht.

```
Mitarbeiter  ──►  Web-Formular  ──►  Google Sheet "Rapporte"  ──►  CSV  ──►  Messerli
(40 parallel)     (ein Link)         (zentrale Ablage)              (1 Import)
```

## Warum Google Sheet + Apps Script

- **Kostenlos** und läuft im vorhandenen Google-Konto.
- Google **hostet die Seite** (kein eigener Server nötig).
- Die zentrale Ablage ist eine **ganz normale Tabelle** – Auswertung und Export mit Bordmitteln.
- Projekte und Namen pflegst du per **Copy-Paste aus Messerli** direkt im Sheet.

## Einrichtung (einmalig, ~15 Minuten)

1. **Google Sheet anlegen:** [sheets.new](https://sheets.new) öffnen, Datei z. B. „Wochenrapport" nennen.
2. **Apps Script öffnen:** im Sheet Menü **Erweiterungen → Apps Script**.
3. **Backend einfügen:** den vorhandenen Inhalt löschen und `apps-script/Code.gs` aus diesem
   Repo komplett hineinkopieren.
4. **Formular als HTML-Datei anlegen:** links auf **+ → HTML**, die Datei exakt `Index` nennen
   (Apps Script ergänzt `.html` automatisch), Inhalt aus `apps-script/Index.html` hineinkopieren.
5. **Speichern** (Disketten-Symbol).
6. **Reiter erzeugen:** Funktion `ensureSheets_` einmal ausführen (oben Funktion wählen → **Ausführen**),
   beim ersten Mal die Berechtigungen bestätigen. Es entstehen die Reiter `Rapporte`, `Projekte`, `Mitarbeiter`.
7. **Veröffentlichen:** **Bereitstellen → Neue Bereitstellung → Typ: Web-App**.
   - *Ausführen als:* **Ich**
   - *Zugriff:* **Jeder** (bzw. „Jeder mit Google-Konto", je nach gewünschter Kontrolle)
   - **Bereitstellen** klicken, den Zugriff autorisieren, die **Web-App-URL** kopieren.
8. **URL an die Mitarbeiter** verteilen. Fertig.

> Nach Änderungen am Code: **Bereitstellen → Bereitstellungen verwalten → Bearbeiten →
> Version: Neu → Bereitstellen** (sonst bleibt die alte Version aktiv).

## Stammdaten pflegen (laufend)

Im Google Sheet:

- **Reiter `Projekte`:** Spalte A = **Projektnummer exakt wie in MesserliPROJEKT**
  (z. B. `26-26581.001`), Spalte B = Bezeichnung (optional, hilft nur bei der Auswahl).
  Einfach aus Messerli kopieren und einfügen.
- **Reiter `Mitarbeiter`:** Spalte A = **Mitarbeiter-Nummer exakt wie in Messerli**,
  Spalte B = Name. Die Datei `mitarbeiter-liste.tsv` in diesem Repo enthält alle 69
  Mitarbeiter mit Nummern zum direkten Einfügen (Stand JahresRapport 20.07.2026).
- **Reiter `Kostenarten`:** Spalte A = Typ (`Arbeit` sowie die Absenzgründe),
  Spalte B = **Kostenart-Nummer exakt wie in Messerli**. `Arbeit` gilt für alle
  produktiven Projektstunden, die Absenzgründe haben je eigene Nummern.
  `Kompensation Überstunden (frei)` mit Kostenart `K-ÜS` wird beim nächsten Öffnen
  der App automatisch ergänzt, falls die Zeile fehlt.

- **Spalte F `Rolle` im Reiter `Mitarbeiter`:** `GL` bei allen, die Ferienanträge und
  Absenzmeldungen bewilligen dürfen. Eine GL-Person braucht zwingend einen PIN (Spalte E)
  und eine E-Mail-Adresse (Spalte C). PINs nie in dieses Repo schreiben.
  Zusätzlich `Dispo` (z. B. `GL, Dispo`) bei der Person, die das Messerli-Dispo führt: Nur sie sieht
  den Block „Fürs Dispo / Outlook“ und die Dispo-Knöpfe. Hat niemand `Dispo`, dürfen es alle GL.

Änderungen sind sofort wirksam – kein erneutes Veröffentlichen nötig.

## Ferienantrag und Absenzmeldung (ab Version 5)

Ersetzt die Papierformulare. Ablauf:

1. Mitarbeiter meldet sich in der App an und öffnet den Reiter **Ferien / Absenz**.
   Ferienantrag oder Absenzmeldung (Militär/Zivilschutz, Weiterbildung, Schule, Kompensation …),
   Von/Bis, **Anzahl Arbeitstage selbst eintragen** (wegen Pensum/Teilzeit, halbe Tage mit .5;
   bei 0.5 Tag Ferien: Abzug Ferien- oder ÜZ-Konto wählen), Bemerkung, bei Absenzen
   Aufgebot/Soldmeldekarte abgegeben.
2. Der Antrag landet im Reiter **`Anträge`** (Status `offen`), alle GL-Personen erhalten eine
   Mail mit dem Link zur App.
3. Die GL meldet sich mit Namen + PIN an und sieht den Reiter **Freigabe**: offene Anträge mit
   Hinweis, wer im gleichen Zeitraum schon abwesend ist. *Bewilligen* oder *Ablehnen*
   (Ablehnung nur mit Begründung). Status, Datum und Name der GL werden gespeichert,
   der Mitarbeiter erhält eine Mail.
4. Solange ein Antrag offen ist, kann ihn der Mitarbeiter zurückziehen.
5. Bewilligte Tage erscheinen automatisch im Wochenrapport, wenn die Woche noch leer ist
   (Ferien Bezug mit dem Tagessoll der Person, halber Tag die Hälfte, halber Tag ab ÜZ-Konto als Kompensation).
   Ab 5.11 rechnen Saldo-Anzeige und Freigabe Tage ↔ Stunden mit diesem Tagessoll (z. B. 60 % = 4.8 h/Tag).
   Ab 5.12 zählt die Freigabe bei Anträgen im Folgejahr den Ferienanspruch dieses Jahres dazu (Spalte J
   „Ferientage pro Jahr“, leer = 27 Tage nach GAV; Stunden = Tage × 8 h × Pensum).
   Ebenfalls ab 5.12: Unter **Freigabe** listet „Bewilligte Abwesenheiten (ab heute)“ alle bewilligten, noch nicht
   ausgebuchten Ferien/Absenzen nach Datum, mit Feriensaldo danach. Die GL kann dort einen bewilligten Antrag
   **stornieren** (Grund Pflicht, Mail an den Mitarbeiter; Status `storniert`, fällt aus Vorbefüllung und Export).
   Mitarbeitende sehen bei ihrem Saldo die eigenen bewilligten, noch nicht gebuchten Ferien und den Saldo danach.
   Ab 5.13: Menü **Wochenrapport → Ferienübersicht erstellen** schreibt den Reiter `Ferienübersicht`: pro Person
   Saldo (Reiter Salden), bewilligte Rest-Ferien dieses Jahres, Saldo Ende Jahr, Anspruch und bewilligte Ferien nächstes
   Jahr, Saldo nach Plan; darunter alle bewilligten Ferien ab heute mit Überschneidungen (gelb).
   Ab 5.14: Menü **Wochenrapport → Ferienplan (Zeitstrahl) erstellen** schreibt den Reiter `Ferienplan`: eine Zeile pro
   Mitarbeiter, eine Spalte pro Arbeitstag (Mo–Fr, ab Montag dieser Woche, mind. 6 Monate, höchstens bis Ende nächstes Jahr).
   Grün `F` = Ferien bewilligt, hellgrün `F?` = Antrag offen, blau = andere bewilligte Absenz (M, W, S, KO, KR, A),
   grau = Feiertag bzw. kein Arbeitstag laut Pensum; Details als Notiz in der Zelle. Unterste Zeile: Anzahl Abwesender
   pro Tag (orange ab 3, rot ab 5; Konstante `ZEITSTRAHL_WARN`).
   Ab 5.15: Menü **Wochenrapport → Ferienplan als Excel** baut den Plan neu und legt `Ferienplan_JJJJ-MM-TT.xlsx`
   im Drive-Ordner `Ferienplan Export` ab (nur dieser Reiter, also ohne PINs) und zeigt einen Download-Link.
   Beim ersten Aufruf fragt Google einmal nach der Berechtigung für „externe Verbindungen“ (Export als Excel).
   Ab 5.16: In der Freigabe zeigt der Block **„Fürs Dispo / Outlook“**, was im Messerli-Dispo noch zu tun ist:
   alle bewilligten Abwesenheiten (auch vergangene), die noch nicht eingetragen sind (Knopf „✓ Im Dispo eingetragen“), und stornierte,
   die schon eingetragen waren (Knopf „✓ Aus Dispo gelöscht“). Gespeichert im Reiter `Anträge`, Spalten U und V
   (Datum + Name; von Hand leeren = wieder offen).
   Ab 5.19: Wurde eine bewilligte Absenz schon direkt aus dem Antrag exportiert (Woche damals nicht abgeschickt),
   bucht der Export dieselbe Absenz aus dem später abgeschickten Wochenrapport nicht nochmals (Hinweis im Export-Dialog).
   Ab 5.20: Ferien werden höchstens mit dem Tagessoll laut Spalte G exportiert (z. B. 7.2 h bei 90 %); mehr wird gekürzt
   und im Export-Dialog gemeldet.
   Ab 5.21: Dispo-Liste und Dispo-Knöpfe nur noch für Rolle `Dispo` (Spalte F); die anderen GL sehen nur den Status.
   Ab 5.22: Reiter `Kontrolle`: Wochen, die durch einen bewilligten Antrag gedeckt sind (Ferien, Militär, Kompensation …),
   sind nicht mehr rot – ohne Rapport blau mit Text (z. B. «Ferien»), mit Rapport zählen die Antragsstunden zum Soll.
   Ab 5.23: Menü **App-Link für Mails festlegen …** – der Link in den Antrag- und Erinnerungsmails kommt aus dieser
   Einstellung (Skripteigenschaft `APP_URL`). Ohne Eintrag liefert Google bei mehreren Bereitstellungen teils eine alte,
   ungültige URL. Nach jedem Wechsel der Bereitstellung den Link neu hinterlegen und mit der Testmail prüfen.
   Tagessoll und Arbeitstage stehen im Reiter `Mitarbeiter`, Spalte G (leer = 8 h) und H (leer = Mo–Fr,
   z. B. „Mo–Do“ oder „Di, Mi, Fr“).
   Spalte I „Keine Zeiterfassung“ (x) blendet die Person im Reiter **Kontrolle** aus (z. B. ohne Rapportpflicht).
   Die Kontrolle färbt eine Woche grün, sobald das Wochensoll laut G/H erreicht ist (z. B. 32 h bei Mo–Do).
   Schickt jemand die Woche nicht ab, nimmt der **Messerli-Export** die bewilligten Ferien/Absenzen trotzdem
   mit: nur Arbeitstage laut Pensum, ohne Feiertage, nur Tage ohne eigenen Eintrag der Person und nicht,
   wenn *Ausgebucht (Sekretariat)* schon abgehakt ist. Die Meldung nach dem Export listet diese Tage auf.
6. Lohnbuchhaltung/Sekretariat haken im Sheet die Spalten *Ausbezahlt (LB)* und
   *Ausgebucht (Sekretariat)* ab.

Salden: Reiter **`Salden`** (A Nr., B Name, C Ferien-Saldo h, D Überstunden-Saldo h, E Überzeit-Saldo h,
F Stand, G Hinweis an Mitarbeiter, H Überstunden-B-Saldo h). Wird wöchentlich aus der Jahresstundenkontrolle (Messerli) neu eingefügt
(ab Zeile 2 alles ersetzen). Spalte G erscheint beim Mitarbeiter als gelber Hinweis unter dem Saldo, z. B.
„Noch nicht erfasst: KW41 (05.–09.10.), KW42 (12.–16.10.)“ (auch die GL sieht ihn beim Antrag).
Spalte H: Messerli verteilt die Mehrstunden pro Woche auf drei Konten (40–45 h Überstunden, 45–50 h
Überstunden B, über 50 h Überzeit). In der App erscheint „Überstunden“ als Summe aller drei Konten.
Die GL sieht bei jedem offenen Antrag den Saldo, bereits bewilligte, noch nicht gebuchte Ferientage und den
Saldo nach diesem Antrag (Tage ≈ Stunden / 8). Mitarbeiter mit PIN sehen nach dem Login ihren eigenen Saldo
(Reiter Woche und Ferien / Absenz), Mitarbeiter ohne PIN nicht.

Problem melden: Unten auf jedem Schirm (auch vor der Anmeldung) gibt es „Problem mit der App melden“.
Die Mail geht an alle mit Rolle `App` in Spalte F (sonst an RAPPORT_EMPFAENGER), mit Schirm, Woche, Version und
Gerät. Höchstens 1 Meldung pro Person in 5 Minuten und 20 pro Stunde insgesamt.

Sicherheit: GL-Rechte prüft nur der Server nach korrektem PIN. Nach 5 falschen PIN-Eingaben
ist der Name 15 Minuten gesperrt. Die Rolle wird nie an den Browser geschickt.

Erinnerung: Menü **Wochenrapport → Erinnerung offene Anträge einrichten (täglich)** einmal
ausführen. Danach erhält die GL jeden Morgen um 7 Uhr eine Mail, wenn Anträge länger als
3 Tage offen sind.

## Kontrolle: Wer hat eingereicht?

Menü **Wochenrapport → Kontrolle aktualisieren** baut den Reiter `Kontrolle`:
alle Mitarbeiter untereinander, die Kalenderwochen (KW) nebeneinander, in den
Zellen die eingereichten Stunden.

- 🟩 Grün = Woche vollständig (≥ Sollzeit 40 h)
- 🟨 Gelb = eingereicht, aber unter 40 h (prüfen)
- 🟥 Rot = nichts eingereicht

Die Woche einer Zeile ergibt sich aus dem **Datum** (Spalte F im Reiter `Rapporte`).
Hat jemand die falsche Woche gewählt, genügt es, das Datum zu korrigieren und die
Kontrolle neu aufzubauen. Ein Datum, das sich nicht lesen lässt (z. B. `29,10,2026`),
wird ab Version 5.8 trotzdem erkannt; was gar nicht lesbar ist, meldet der Messerli-Export als Warnung.

Damit siehst du auf einen Blick, wem du nachlaufen musst, bevor du den
Messerli-Export machst.

## Export nach Messerli

Das Importformat wurde mit dem Messerli-Support geklärt (Ticket BUS-SUP-27446,
`Muster_Arbeitszeitimport-Vorlage.csv`):

```
Datum;Projektnummer;Mitarbeiter Nummer;Mitarbeiter;Bemerkung;Kostenart-Nummer;Dauer
16.01.2026;26-26581.001;303;Markus Müller;Lampe montieren;102;08:00
```

- Spaltenreihenfolge darf abweichen; ohne Von/Bis-Zeiten genügt die Spalte **Dauer**.
- Projektnummern, Mitarbeiternummern und Kostenartnummern müssen **exakt** den
  Nummern aus MesserliPROJEKT entsprechen.

Im Sheet: Menü **Wochenrapport → Messerli-Export erstellen …** – die CSV wird im Drive abgelegt und der Link angezeigt.

Ab Version 5.9 gibt es zwei Arten:

- **Ja = alle noch nicht exportierten Rapporte (empfohlen).** Jede exportierte Zeile bekommt im Reiter
  `Rapporte` in Spalte J „Exportiert am“ einen Zeitstempel. Der nächste Export nimmt nur Zeilen ohne
  Zeitstempel – verspätet abgegebene Wochen (Nachzügler) gehen so nicht mehr verloren, und nichts wird doppelt exportiert.
  Beim ersten Mal fragt der Export, bis zu welchem Datum die Rapporte schon in Messerli sind, und markiert diese.
- **Nein = Datumsbereich** (von/bis als TT.MM.JJJJ), z. B. um eine Datei nochmals zu erstellen.

**Letzte Abgabe gilt:** Schickt jemand dieselbe Woche nochmals ab, ersetzt die neue Abgabe die alte.
Noch nicht exportierte alte Zeilen werden gelöscht. War die alte Version schon exportiert, bleibt sie mit
Status „ersetzt …“ (Spalte K) stehen; der nächste Export bucht nur die Differenz und listet auf, welche
Buchungen in Messerli von Hand zu löschen sind. Die App zeigt dem Mitarbeiter einen entsprechenden Hinweis.
Ab Version 5.10 gilt das nur, wenn die neue Abgabe mindestens einen Tag der alten enthält. Reicht jemand nur
andere Tage nach (z. B. den Samstag zu einer schon abgegebenen Mo–Fr-Woche), wird die neue Abgabe als
**Nachtrag** ergänzt und die alte bleibt stehen.

**Vortag Feiertag:** Am Arbeitstag vor einem Feiertag gilt 7 h statt 8 h Sollzeit (Teilzeit anteilig). Das wirkt
bei bewilligten Ferien/Absenzen (Vorbefüllung und Export) und im Wochensoll der Kontrolle; Feiertage selbst
zählen dort nicht zum Soll.

Dabei gilt:

- `Dauer` wird aus den Dezimalstunden umgerechnet (8.5 → `08:30`).
- Produktive Stunden: `Projektnummer` = Auftrag-Nr., Kostenart = Zeile `Arbeit`.
- Absenzen (Ferien, Krank, …): `Projektnummer` leer, Absenzgrund in `Bemerkung`,
  Kostenart aus dem Reiter `Kostenarten`.
- Fehlende Mitarbeiter- oder Kostenart-Nummern werden beim Export als Warnung gemeldet.

Der Reiter **`Rapporte`** (Rohdaten) hat die Spalten:

| Zeitstempel | Mitarbeiter Nr. | Mitarbeiter | Woche vom | Rapport Nr. | Datum | Auftrag Nr. | Stunden |
|---|---|---|---|---|---|---|---|

Laut Messerli-Support dauert das Einrichten und Testen des Imports auf deren Seite
ca. 2–3 h (Fr. 180.–/h); weitere Module werden nicht benötigt.

## Struktur dieses Repos

```
wochenrapport/
├─ apps-script/
│  ├─ Code.gs             Backend: Formular, zentrale Ablage, Messerli-CSV-Export
│  └─ Index.html          Web-Formular (Stundenerfassung, Ferien/Absenz-Antrag, GL-Freigabe)
├─ mitarbeiter-liste.tsv  69 Mitarbeiter (Nr. + Name) zum Einfügen in den Reiter "Mitarbeiter"
└─ README.md              diese Anleitung
```

## Offene Punkte / nächste Ausbaustufe

- **Kostenart-Nummern** im Reiter `Kostenarten` eintragen (aus MesserliPROJEKT übernehmen).
- **Projektnummern** im Reiter `Projekte` einfügen (exakt wie in Messerli, z. B. `26-26581.001`).
- Import auf Messerli-Seite einrichten/testen lassen (Angebot Support: ca. 2–3 h à Fr. 180.–).
- Optional: Visum-Schritt für Wochenrapporte durch Vorgesetzte.
- Geplant: aktueller Stunden- und Feriensaldo in der App (aus Messerli-Excel).
