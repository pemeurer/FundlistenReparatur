# Fundlisten-Reparatur

Repariert archäologische **Fundlisten in Excel** (`.xlsx`), bei denen Kürzel, Material, Ansprache und
Datierung nicht mehr zusammenpassen – typischerweise, weil in einer Spalte einzelne Zellen eingefügt oder
gelöscht wurden und dadurch alles darunter um eine Zeile verrutscht ist. Wahlweise werden die Fehler nur
**farbig markiert**, ohne etwas zu verändern.

![Hauptfenster](docs/screenshot.png)

## ⬇️ Herunterladen und starten

**Ohne Python (empfohlen):** Unter [Releases](https://github.com/pemeurer/FundlistenReparatur/releases)
die passende Datei laden und entpacken:

| System | Datei | Start |
|---|---|---|
| Windows | `Fundlisten-Reparatur-Windows.zip` | `Fundlisten-Reparatur.exe` doppelklicken |
| macOS (M1/M2/M3 …) | `Fundlisten-Reparatur-macOS-AppleSilicon.zip` | `Fundlisten-Reparatur.app` |
| macOS (Intel) | `Fundlisten-Reparatur-macOS-Intel.zip` | `Fundlisten-Reparatur.app` |

> macOS: Die App ist nicht von Apple signiert. Beim ersten Start **Rechtsklick → Öffnen** wählen
> (oder im Terminal `xattr -cr Fundlisten-Reparatur.app`).
> Windows: Bei einer SmartScreen-Warnung „Weitere Informationen → Trotzdem ausführen“.

**Mit Python 3.9 oder neuer:** Projekt herunterladen (**Code → Download ZIP**), entpacken und

- **Windows:** `start.bat` doppelklicken
- **macOS / Linux:** `start.command` doppelklicken (bzw. `./start.command`)

Die Startdatei installiert beim ersten Mal das benötigte Paket `openpyxl` und öffnet das Programm.
Das eigentliche Programm ist **`Fundlisten-Reparatur.pyw`** – die `fl_*.py`-Dateien sind Bausteine,
die nicht einzeln gestartet werden müssen.

## So funktioniert es

1. **„Fundliste öffnen …“** – die Datei wird nur gelesen und analysiert.
2. Links erscheinen alle Befunde, nach Kategorien geordnet. Ein Klick zeigt rechts die Erklärung und die
   ganze Zeile „Aktuell“ / „Nach Reparatur“. Häkchen anklicken (oder Leertaste) = Reparatur an/aus,
   Plus/Minus = Kategorie auf-/zuklappen, Suchfeld z. B. „370“, „iwws“ oder „K3613“.
3. **„Speichern / Exportieren …“** – im Dialog wählen:
   - **Ausgewählte Reparaturen anwenden** (alle, nur einzelne – je nach Häkchen) oder
     **nichts reparieren**, und/oder
   - **gefundene Stellen farbig markieren**: grün = repariert, hellrot = Fehler nicht repariert,
     pfirsich = Hinweis / Entscheidung offen.

   ![Export-Dialog](docs/export-dialog.png)

Gespeichert wird immer als **neue Datei** samt Protokoll (`…_Protokoll.csv`) – das Original bleibt
unverändert. Formatierung, Spaltenbreiten, Filter usw. bleiben exakt erhalten, weil nur die betroffenen
Zellen im Excel-XML geändert werden.

## Was erkannt wird

| | standardmäßig |
|---|---|
| Spalte verrutscht – auch von Hand eingetragene Werte werden an ihre richtige Zeile zurückgeschoben | repariert |
| Formel verweist auf eine falsche Zeile, Formel fehlt, fester Wert oder Leerzeichen statt Formel | repariert |
| Summenzeile (GESAMTANZAHL) erfasst nicht alle Zeilen, versehentlich kopierte Formel | repariert |
| Nachschlagebereich (ObjKuerzelliste usw.) zu klein | repariert |
| Rote Warnmarkierung für künftige Unstimmigkeiten in die Liste einbauen | eingebaut |
| Handeintrag passt nicht zum Kürzel (z. B. Ansprache „Kammzahn“ bei „tk“) | bleibt – bitte entscheiden |
| Übertragsformeln (AnspracheVon, Datum) mit #BEZUG!, abweichende Aktivitätsnummer | optional |
| Kürzel/Code steht nicht in der Liste | Hinweis |

Von Hand eingetragene Ansprachen und Datierungen gehen nie verloren, solange das nicht ausdrücklich gewählt wird.
Hell- und Dunkelmodus: Knopf oben rechts.

## Leere Vorlage mit automatischer Prüfung

`fl_vorlage.py` erzeugt aus einer Fundliste eine **leere Vorlage**, die Fehler schon beim Eintragen
hervorhebt und begründet (Spalte „Prüfung“, farbige Markierung, Warnmeldungen, Blatt „Anleitung“).
Material, Ansprache und Datierung lesen dort immer die eigene Zeile – eingefügte oder gelöschte Zellen
können nichts mehr unbemerkt verschieben.

```bash
python fl_vorlage.py QUELLE.xlsx ZIEL.xlsx
```

(Unter Windows mit installiertem Excel wird die Vorlage gleich fertig berechnet.)

## Beispiele

Im Ordner [`beispiele/`](beispiele) liegen **ausschließlich fiktive** Dateien:

- `Beispiel_Fundliste_fiktiv.xlsx` – erfundene Funde mit absichtlich eingebauten Fehlern
  (verrutschte Spalte ab Zeile 35, fehlende Formel, zu kurze Summe …), erzeugt mit
  `tools/beispiel_erzeugen.py`
- `Fundliste_Vorlage_mit_Pruefung_Beispiel.xlsx` – daraus erzeugte Vorlage (mit der kleinen fiktiven Kürzelliste)

## Für Entwickler

```bash
pip install -r requirements.txt pytest
pytest -q
python fl_core.py EINGABE.xlsx [AUSGABE.xlsx]     # Reparatur ohne Oberfläche
```

| Datei | Aufgabe |
|---|---|
| `Fundlisten-Reparatur.pyw` | Oberfläche (Startpunkt) |
| `fl_core.py` | Analyse und Reparatur |
| `fl_xlsx.py` | schreibt nur die geänderten Zellen direkt ins Excel-XML |
| `fl_formula.py` | Formel-Zerlegung und -Berechnung |
| `fl_theme.py` | Hell/Dunkel-Farbschema, selbst gezeichnete Kästchen |
| `fl_vorlage.py` | leere Vorlage mit Prüfung erzeugen |

Die Programmdateien für Windows und macOS baut GitHub Actions bei jedem Versions-Tag (`v*`) automatisch.

## 📄 Lizenz

© 2026 Peter Meurer. Freie Software unter der **GNU General Public License, Version 3 oder später**
(`GPL-3.0-or-later`), siehe [LICENSE](LICENSE).

## ⚠️ Haftungsausschluss

Dieses Programm wird **ohne jede Gewährleistung** bereitgestellt – auch ohne die stillschweigende
Gewährleistung der Marktreife oder der Eignung für einen bestimmten Zweck (siehe GPL, Abschnitte 15 und 16).
Die Nutzung erfolgt **auf eigene Verantwortung**. Der Autor übernimmt, soweit gesetzlich zulässig, keine
Haftung für Schäden, Datenverluste, fehlerhafte Reparaturen oder Fehlinterpretationen der Ergebnisse.

Die automatische Analyse ist eine Hilfe und kann irren oder Fehler übersehen. Bitte Ergebnisse vor der
Weiterverwendung prüfen (z. B. anhand des Protokolls) und Originaldateien gesondert sichern. Das Programm
überschreibt das Original nur auf ausdrückliche Nachfrage und legt dann vorher eine Sicherungskopie an.

## ☕ Unterstützung

Unterstützung und Weiterentwicklung sind willkommen: [paypal.me/PeMeurer](https://paypal.me/PeMeurer)
