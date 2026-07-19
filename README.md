# Workshop-Zuordnung

Dieses kleine Python-Projekt plant:

- Workshops auf Schienen
- Workshops auf Raeume
- Teilnehmende auf Workshops
- Moderierende in ihre eigenen Workshops

Die Optimierung basiert auf `OR-Tools CP-SAT`.

## Annahmen in Version 1

- Jeder Workshop findet genau einmal statt.
- Pro Schiene kann eine Person genau einen Workshop besuchen oder selbst einen Workshop leiten.
- Alle Personen sind in jeder Schiene entweder als teilnehmende Person oder als moderierende Person eingeplant.
- Raumkapazitaeten duerfen nicht ueberschritten werden.
- Workshops koennen von einer oder zwei Personen geleitet werden.
- Eine Person kann hoechstens drei Workshops leiten.
- Standardmaessig gibt jede Person neun eindeutige, priorisierte Workshop-Wuensche ab.
- Die Prioritaeten der Workshop-Wuensche werden maximiert.

## Setup

```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
```

## Demo-Daten erzeugen

```bash
.venv/bin/python generate_demo_data.py demo_data.json
```

Oder direkt als Excel:

```bash
.venv/bin/python generate_demo_data.py demo_data.xlsx
```

Parametrisiert:

```bash
.venv/bin/python generate_demo_data.py demo_data.xlsx --workshops 30 --choices 9 --tracks 5 --participants 80 --seed 42
```

Wichtige Generator-Grenzen:

- `--choices` muss zwischen `1` und `10` liegen.
- `--workshops` muss mindestens `2` sein.
- `--tracks` darf nicht groesser sein als `--workshops`.
- `--participants` muss mindestens so gross sein wie `--workshops`, damit jeder Workshop eine eindeutige Leitung bekommt.
- `--choices` darf hoechstens `workshops - 1` sein, weil Leitende ihre eigenen Workshops nicht waehlen.

## Excel-Vorlage erzeugen

```bash
.venv/bin/python create_excel_template.py workshop_template.xlsx
```

## Solver ausfuehren

```bash
.venv/bin/python workshop_optimizer.py demo_data.json --output-json demo_output.json --output-text demo_report.txt
```

Mit Excel-Eingabe:

```bash
.venv/bin/python workshop_optimizer.py workshop_template.xlsx --output-json output.json --output-text report.txt
```

## Streamlit-Oberflaeche starten

```bash
.venv/bin/streamlit run app.py
```

Die App bietet:

- Upload fuer `.xlsx`, `.xlsm` und `.json`
- Download fuer die Excel-Vorlage
- konfigurierbaren Download synthetischer Demo-Daten als Excel und JSON
- Ergebnisansicht fuer Raum- und Workshop-Planung
- Teilnehmendenplaene mit Filter
- Download von Bericht, JSON und Excel-Ergebnis

## Excel-Format

Die `.xlsx`-Datei besteht aus diesen Tabellenblaettern:

- `Settings`: optionale Solver-Einstellungen
- `Tracks`: eine Zeile pro Schiene
- `Rooms`: eine Zeile pro Raum
- `Workshops`: eine Zeile pro Workshop
- `Participants`: eine Zeile pro Person mit E-Mail, Leitungsangaben und Prioritaeten

### Blatt `Settings`

Pflichtspalten:

- `key`
- `value`

Sinnvolle Eintraege:

- `time_limit_seconds`
- `num_workers`
- `optimization_mode` mit `preference` oder `fairness`
- `preference_weights` als Komma-Liste, standardmaessig `100,70,45,25,10,5,4,3,2`

### Blatt `Tracks`

Pflichtspalten:

- `track_name`

Wenn das Blatt fehlt oder leer ist, werden standardmaessig `Schiene 1` bis `Schiene 4` verwendet.

### Blatt `Rooms`

Pflichtspalten:

- `id`
- `name`
- `capacity`

### Blatt `Workshops`

Pflichtspalten:

- `workshop_id`
- `title`

Empfohlene Spalten:

- `fixed_track`
- `fixed_room`

Die Leitungen werden im neuen Format nicht hier, sondern im Blatt
`Participants` eingetragen. Das bisherige Format mit `leader_ids`, `leader_1`
und `leader_2` bleibt weiterhin lesbar.

### Blatt `Participants`

Pflichtspalten:

- `Name`
- `Email`

Leitungsspalten:

- `Hosted/Co-hosted 1`
- `Hosted/Co-hosted 2`
- `Hosted/Co-hosted 3`

Prioritaetsspalten:

- `Priority 1` bis `Priority 9`

Die Anzahl ausgefuellter, eindeutiger Wahlen muss der Anzahl der Werte in
`preference_weights` entsprechen. Damit bleiben aeltere Dateien mit sechs
Gewichten kompatibel; die neue Vorlage verlangt neun Wahlen.

Die E-Mail-Adresse wird als eindeutige Personen-ID verwendet. Kommt dieselbe
E-Mail mehrfach vor, wird die letzte Zeile der Tabelle verwendet und die App
zeigt einen Hinweis. Ein Zeitstempel wird nicht benoetigt und nicht erwartet.

Workshop-IDs werden als vollstaendiger Text verglichen. Eine ID wie
`#24 / #28` bleibt deshalb eine einzige Workshop-Referenz und wird nicht am
Schraegstrich aufgeteilt. Jede Person darf in den Hosted/Co-hosted-Spalten
hoechstens drei verschiedene Workshops angeben.

## Datenformat

```json
{
  "tracks": ["Schiene 1", "Schiene 2", "Schiene 3", "Schiene 4"],
  "rooms": [
    {"id": "r1", "name": "Aula", "capacity": 22},
    {"id": "r2", "name": "Raum Blau", "capacity": 16}
  ],
  "workshops": [
    {"id": "ws01", "title": "Impro-Theater", "leaders": ["p01"]},
    {"id": "ws02", "title": "Podcasting", "leaders": ["p02", "p03"]}
  ],
  "participants": [
    {"id": "p01", "name": "Alex", "choices": ["ws02", "ws01", "ws05", "ws09", "ws12", "ws08", "ws14", "ws16", "ws18"]},
    {"id": "p02", "name": "Kim", "choices": ["ws01", "ws04", "ws03", "ws06", "ws10", "ws11", "ws13", "ws15", "ws19"]}
  ],
  "preference_weights": [100, 70, 45, 25, 10, 5, 4, 3, 2],
  "solver": {
    "time_limit_seconds": 30,
    "num_workers": 8,
    "optimization_mode": "preference"
  }
}
```

## Wichtige Felder

- `tracks`: Namen der Schienen. Wenn das Feld fehlt, kann alternativ `track_count` gesetzt werden.
- `rooms`: Raeume mit Kapazitaet fuer Teilnehmende; Hosts und Co-Hosts belegen keinen dieser Plaetze.
- `workshops`: Jeder Workshop hat eine ID und einen Titel. Ohne Host faellt er automatisch aus.
- `participants`: Alle Personen, inklusive der leitenden Personen.
- `choices`: Priorisierte Workshop-IDs. Nicht gewaehlte Workshops koennen als Fallback trotzdem zugeteilt werden.
- `preference_weights`: Bewertung der Rangplaetze. Der Generator kuerzt die Skala `[100, 70, 45, 25, 10, 5, 4, 3, 2, 1]` auf die gewuenschte Anzahl Wahlen.
- `solver.optimization_mode`: `preference` maximiert wie bisher die Gesamtpunktzahl. `fairness` minimiert zuerst die hoechste individuelle Wunschabweichung, dann Fallback-Zuordnungen, und maximiert danach die Wunschpunkte.

Das gezeigte JSON ist das interne bzw. bisherige kanonische Format. Beim
Excel-Import werden `Email`, `Hosted/Co-hosted 1` bis `3` und `Priority 1` bis
`9` automatisch in diese Struktur uebersetzt.

## Ausfallende Workshops

Ein Workshop ohne Host oder Co-Host wird nicht als Eingabefehler behandelt,
sondern faellt aus. Die App und der Bericht zeigen dazu beispielsweise:

```text
Kein Host fuer #09: Workshop faellt aus; nachfolgende Prioritaeten ruecken auf.
```

Der Workshop wird aus allen Wunschlisten entfernt. Hat eine Person `#09`
beispielsweise auf Rang 4 gewaehlt, wird der bisherige Rang 5 zu Rang 4 usw.
Diese Person hat danach keinen Rang 9 mehr. Die Optimierung wird mit den
verbleibenden Workshops normal durchgefuehrt.

## Eingabefehler

Die Datei wird vor der Berechnung vollstaendig geprueft. Erreichbare Fehler
aus Blaettern, Spalten, Zeilen und Referenzen werden gesammelt und gemeinsam
als nummerierte Liste angezeigt, statt nach dem ersten Fehler abzubrechen.

## Optimierungsmodi

Im Standardmodus `preference` maximiert der Solver die Summe aller
Wunschpunkte. Das liefert eine hohe Gesamtpunktzahl, kann aber einzelne
Personen schlechter stellen.

Im Modus `fairness` bewertet der Solver jede Teilnahme mit
Wunschabweichungspunkten. Sie beschreiben, wie weit die erhaltenen Workshops
von der Wunschliste entfernt sind; niedriger ist besser:

- Rang 1: 0
- Rang 2: 1
- Rang 3: 3
- Rang 4: 6
- Rang 5: 10
- Rang 6: 15
- Rang 7: 21
- Rang 8: 28
- Rang 9: 36
- ohne Wunsch: 45

Die Punkte werden pro Person ueber alle besuchten Schienen addiert.
Leitungs-Schienen zaehlen 0 Punkte. Dann optimiert der Solver in dieser
Reihenfolge:

1. die hoechste individuelle Wunschabweichung minimieren
2. Zuordnungen ohne Wunsch minimieren
3. die Wunschpunkte maximieren

Fairness-Optimierung ist rechnerisch anspruchsvoller als der Standardmodus.
Fuer groessere Datensaetze ist ein hoeheres `time_limit_seconds`, zum Beispiel
`60`, sinnvoll.

## Ausgabe

Der Solver erzeugt:

- die Workshop-Planung pro Schiene und Raum
- die persoenlichen Plaene pro Person
- Kennzahlen zu erfuellten Wunsch-Raengen
- Fairness-Kennzahlen wie maximale Wunschabweichungspunkte und Personen mit Fallback-Zuordnung

## Sinnvolle naechste Ausbaustufen

- fixe Schienen oder fixe Raeume fuer einzelne Workshops
- Mindestgroessen fuer Workshops
- Raummerkmale wie Beamer, Stuhlkreis oder Ruhe
- Fairness-Ziele, damit die Wunsch-Erfuellung gleichmaessiger verteilt wird
