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
- Download fuer Vorlage und Demo-Datei
- Ergebnisansicht fuer Raum- und Workshop-Planung
- Teilnehmendenplaene mit Filter
- Download von Bericht, JSON und Excel-Ergebnis

## Excel-Format

Die `.xlsx`-Datei besteht aus diesen Tabellenblaettern:

- `Settings`: optionale Solver-Einstellungen
- `Tracks`: eine Zeile pro Schiene
- `Rooms`: eine Zeile pro Raum
- `Workshops`: eine Zeile pro Workshop
- `Participants`: eine Zeile pro Person mit `choice_1` bis `choice_6`

### Blatt `Settings`

Pflichtspalten:

- `key`
- `value`

Sinnvolle Eintraege:

- `time_limit_seconds`
- `num_workers`
- `preference_weights` als Komma-Liste, z. B. `100,70,45,25,10,5`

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

- `leader_ids` mit komma-getrennten Personen-IDs, z. B. `p01,p02`
- `leader_1`
- `leader_2`
- `fixed_track`
- `fixed_room`

Alternativ zu `leader_ids` funktionieren auch einzelne Spalten wie `leader_1` und `leader_2`.

### Blatt `Participants`

Pflichtspalten:

- `participant_id`
- `name`

Wunschspalten:

- `choice_1`
- `choice_2`
- `choice_3`
- `choice_4`
- `choice_5`
- `choice_6`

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
    {"id": "p01", "name": "Alex", "choices": ["ws02", "ws01", "ws05", "ws09", "ws12", "ws08"]},
    {"id": "p02", "name": "Kim", "choices": ["ws01", "ws04", "ws03", "ws06", "ws10", "ws11"]}
  ],
  "preference_weights": [100, 70, 45, 25, 10, 5],
  "solver": {
    "time_limit_seconds": 30,
    "num_workers": 8
  }
}
```

## Wichtige Felder

- `tracks`: Namen der Schienen. Wenn das Feld fehlt, kann alternativ `track_count` gesetzt werden.
- `rooms`: Raeume mit Kapazitaet.
- `workshops`: Jeder Workshop hat eine ID, einen Titel und mindestens eine leitende Person.
- `participants`: Alle 60 Personen, inklusive der leitenden Personen.
- `choices`: Priorisierte Workshop-IDs. Nicht gewaehlte Workshops koennen als Fallback trotzdem zugeteilt werden.
- `preference_weights`: Bewertung der Rangplaetze. Standard ist `[100, 70, 45, 25, 10, 5]`.

## Ausgabe

Der Solver erzeugt:

- die Workshop-Planung pro Schiene und Raum
- die persoenlichen Plaene pro Person
- Kennzahlen zu erfuellten Wunsch-Raengen

## Sinnvolle naechste Ausbaustufen

- fixe Schienen oder fixe Raeume fuer einzelne Workshops
- Mindestgroessen fuer Workshops
- Raummerkmale wie Beamer, Stuhlkreis oder Ruhe
- Fairness-Ziele, damit die Wunsch-Erfuellung gleichmaessiger verteilt wird
