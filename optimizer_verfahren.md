# Verfahren des Python-Optimierers

Diese Beschreibung bezieht sich auf den Python-Optimierer in
`workshop_optimizer.py`, nicht auf die Excel/VBA-Variante. Der Optimierer
nutzt OR-Tools CP-SAT und loest ein ganzzahliges Optimierungsproblem mit
Booleschen Entscheidungsvariablen.

## Ziel

Es werden gleichzeitig drei Dinge geplant:

- welcher Workshop in welcher Schiene stattfindet
- welcher Raum diesem Workshop zugeordnet wird
- welche Person in jeder Schiene welchen Workshop besucht oder selbst leitet

Das Ziel ist, die erfuellten Workshop-Wuensche der Teilnehmenden moeglichst
hoch zu bewerten. Standardmaessig zaehlt ein Erstwunsch 100 Punkte, ein
Zweitwunsch 70 Punkte, danach 45, 25, 10, 5, 4, 3 und 2 Punkte. Nicht
gewaehlte Fallback-Zuordnungen sind erlaubt, bringen aber 0 Punkte.

## Eingangsdaten

Der Optimierer verarbeitet JSON-Daten oder eine Excel-Datei als Eingabeformat.
Die eigentliche Optimierung findet aber in Python statt.

Benutzt werden:

- Schienen, zum Beispiel `Schiene 1` bis `Schiene 4`
- Raeume mit ID, Name und Kapazitaet
- Workshops mit ID, Titel und leitenden Personen
- optional feste Schienen oder feste Raeume fuer einzelne Workshops
- Personen mit ID, Name und priorisierten Workshop-Wuenschen
- optionale Solver-Einstellungen wie Zeitlimit, Anzahl paralleler Worker und
  Optimierungsmodus

Im aktuellen Excel-Format wird die Personen-ID aus `Email` gebildet. Die
Spalten `Hosted/Co-hosted 1` bis `3` erzeugen die Workshop-Leitungen; die
Spalten `Priority 1` bis `9` erzeugen die priorisierten Wuensche. Ein
Zeitstempel ist nicht erforderlich. Aeltere Excel-Dateien mit
`participant_id`, `choice_n` und Leitungen im Blatt `Workshops` bleiben
kompatibel.

Wenn keine Schienen angegeben sind, werden standardmaessig vier Schienen
erzeugt. Wenn keine Wunschgewichte angegeben sind, gilt:

```text
[100, 70, 45, 25, 10, 5, 4, 3, 2]
```

## Vorpruefung

Vor dem Loesen prueft der Optimierer die Daten:

- Es muss mindestens eine Schiene, ein Raum, ein Workshop und eine Person
  vorhanden sein.
- Die Anzahl der Workshops darf nicht groesser sein als
  `Anzahl Schienen * Anzahl Raeume`.
- Raum-IDs, Workshop-IDs und Personen-IDs muessen eindeutig sein.
- Raumkapazitaeten muessen positiv sein.
- Workshops ohne leitende Person fallen aus und werden nicht eingeplant.
- Die Zahl der priorisierten Wahlen pro Person muss der Zahl der
  Wunschgewichte entsprechen; im Standard sind das neun.
- Workshop-Wuensche duerfen pro Person nicht doppelt vorkommen.
- Alle Wunsch-Workshop-IDs muessen existieren.
- Alle leitenden Personen muessen als Personen existieren.
- Eine Person darf hoechstens drei Workshops leiten.

Die erreichbaren Fehler werden gesammelt und gemeinsam als nummerierte Liste
ausgegeben. Ein Workshop ohne Host ist kein Fehler: Er wird mit einer
Anmerkung aus der Berechnung entfernt. Wenn er in einer Wunschliste vorkommt,
ruecken alle nachfolgenden Prioritaeten dieser Person um einen Rang auf.

## Entscheidungsvariablen

Der Optimierer legt Boolesche Variablen an.

### Workshop-Platzierung

```text
workshop_slot[w, t, r]
```

Diese Variable ist 1, wenn Workshop `w` in Schiene `t` im Raum `r`
stattfindet. Sonst ist sie 0.

Daraus wird abgeleitet:

```text
workshop_in_track[w, t] = Summe ueber alle Raeume von workshop_slot[w, t, r]
```

Diese Groesse sagt, ob Workshop `w` in Schiene `t` liegt.

### Teilnahme

```text
attendance[p, w, t]
```

Diese Variable ist 1, wenn Person `p` in Schiene `t` den Workshop `w`
besucht. Sonst ist sie 0.

Leitungen werden nicht ueber `attendance` als Teilnehmende eingeplant. Wenn
eine Person in einer Schiene einen Workshop leitet, gilt diese Person in
dieser Schiene bereits als belegt.

## Harte Nebenbedingungen

Der Optimierer setzt folgende Regeln, die immer eingehalten werden muessen:

1. Jeder Workshop findet genau einmal statt, also in genau einer Kombination
   aus Schiene und Raum.
2. In jeder Kombination aus Schiene und Raum darf hoechstens ein Workshop
   liegen.
3. Eine Person darf pro Schiene genau eine Sache tun: entweder einen Workshop
   besuchen oder einen eigenen Workshop leiten.
4. Eine Person darf in derselben Schiene hoechstens einen Workshop leiten.
5. Leitende Personen besuchen ihre eigenen Workshops nicht als Teilnehmende.
6. Eine Person darf einen Workshop nur in der Schiene besuchen, in der dieser
   Workshop auch tatsaechlich stattfindet.
7. Die Raumkapazitaet darf nicht ueberschritten werden. Dabei zaehlen
   ausschliesslich Teilnehmende gegen die Kapazitaet. Hosts und Co-Hosts
   werden separat ausgewiesen und belegen keine Teilnehmendenplaetze.
8. Wenn fuer einen Workshop eine feste Schiene angegeben ist, muss er in
   genau dieser Schiene liegen.
9. Wenn fuer einen Workshop ein fester Raum angegeben ist, muss er in genau
   diesem Raum liegen.

## Zielfunktion im Modus `preference`

Der Standardmodus `preference` maximiert die Summe aller Wunschpunkte:

```text
Summe ueber alle Personen, Workshops und Schienen:
Wunschgewicht[p, w] * attendance[p, w, t]
```

Ein Workshop, den eine Person nicht gewaehlt hat, hat Gewicht 0. Er kann also
als Fallback zugeteilt werden, wenn die harten Bedingungen sonst keine bessere
Loesung zulassen oder die Wunschverteilung es erfordert.

Wichtig: Dieser Modus minimiert nicht direkt die Anzahl schlechter
Einzelergebnisse und verteilt Fairness nicht explizit gleichmaessig. Er sucht
die global hoechste Gesamtpunktzahl.

## Zielfunktion im Modus `fairness`

Der Modus `fairness` optimiert die Verteilung fairer. Dazu bekommt jede
Teilnahme Wunschabweichungspunkte:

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

Pro Person werden diese Wunschabweichungspunkte summiert. Sie messen die
Abweichung der erhaltenen Workshops von der Wunschliste; ein niedriger Wert
ist besser. Leitungs-Schienen zaehlen dabei neutral. Danach optimiert der
Solver lexikografisch:

1. die maximale individuelle Wunschabweichung minimieren
2. die Anzahl der Zuordnungen ohne Wunsch minimieren
3. die Wunschpunkte maximieren

So wird zuerst verhindert, dass einzelne Personen besonders schlecht
wegkommen. Erst danach zaehlt die reine Gesamtpunktzahl.

Der Fairness-Modus ist rechnerisch anspruchsvoller als der Standardmodus. Bei
groesseren Datensaetzen sollte das Zeitlimit eher auf 60 Sekunden oder mehr
gesetzt werden.

## Loesung

Der CP-SAT-Solver sucht eine Belegung aller Variablen, die alle harten
Nebenbedingungen erfuellt und je nach Modus entweder die Gesamtpunktzahl
maximiert oder die Fairness-Zielfunktion optimiert.

Standardwerte:

- Zeitlimit: 30 Sekunden
- parallele Worker: 8

Wenn der Solver eine optimale oder zumindest zulaessige Loesung findet, wird
das Ergebnis ausgewertet. Wenn keine zulaessige Loesung gefunden wird, meldet
der Optimierer einen Fehler.

## Ausgabe

Aus den gesetzten Variablen erzeugt der Optimierer:

- einen Plan pro Schiene und Raum
- pro Workshop die leitenden Personen, Teilnehmenden, Raumkapazitaet und
  Belegung
- pro Person den eigenen Plan ueber alle Schienen
- Kennzahlen, wie oft Rang 1, Rang 2 usw. erfuellt wurde
- Anzahl der Fallback-Zuordnungen ohne Wunsch
- Anzahl der Personen mit Fallback-Zuordnung
- maximale Wunschabweichungspunkte einer Person
- die erreichte Gesamtpunktzahl der Zielfunktion

## Kurzfassung

Der Optimierer baut ein CP-SAT-Modell. Zuerst werden alle moeglichen
Workshop-Raum-Schienen-Kombinationen und alle moeglichen
Person-Workshop-Schienen-Teilnahmen als Ja/Nein-Variablen angelegt. Dann
werden Kapazitaeten, Leitungskonflikte, eindeutige Workshop-Platzierungen und
Teilnahme-Regeln als harte Bedingungen eingetragen. Anschliessend maximiert
der Solver im Standardmodus die Summe der erfuellten Wunschpunkte. Im
Fairness-Modus minimiert er zuerst die hoechste individuelle
Wunschabweichung, dann Fallback-Zuordnungen, und maximiert danach die
Wunschpunkte.
