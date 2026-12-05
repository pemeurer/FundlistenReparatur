# SPDX-License-Identifier: GPL-3.0-or-later
"""Erzeugt die FIKTIVE Beispiel-Fundliste für Tests und Vorführung.

Alle Funde, Namen und Projektnummern sind erfunden. Der Aufbau entspricht einer
üblichen Fundliste (Fundliste / Einzelfunddaten / ObjKuerzelliste / Begriffslisten).
Absichtlich eingebaute Fehler – genau die Schäden, die das Programm reparieren soll:

* Spalte Material (K) ab Zeile 35 um eine Zeile nach unten verrutscht (inkl. Handeintrag)
* fehlende Formel (Datierung Zeile 12, Kommentarlänge Zeile 25)
* fester Wert statt Formel (Ansprache Zeile 15)
* Handeintrag weicht vom Kürzel ab (Ansprache „Kammzahn“ Zeile 18)
* unbekanntes Kürzel (Zeile 22), Formel aus Ansprache versehentlich in „Anzahl“ (Zeile 28)
* hochgezählte Aktivitätsnummern (Zeilen 40–42), #BEZUG! in AnspracheVon (Zeile 30)
* Summenzeile erfasst nicht alle Zeilen

Aufruf:  python tools/beispiel_erzeugen.py  [Zieldatei]
"""
import datetime
import os
import random
import subprocess
import sys

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DEFAULT = os.path.join(ROOT, "beispiele", "Beispiel_Fundliste_fiktiv.xlsx")

FONT = Font(name="Verdana", size=9)
BOLD_RED = Font(name="Verdana", size=9, bold=True, color="FF0000")


def fill(c):
    return PatternFill("solid", start_color=c, end_color=c)


MATERIAL = [("wk900001", "Irdenware (Material)"), ("wk900002", "Grauware"), ("wk900003", "Steinzeug (Material)"),
            ("wk900004", "Glas (Material)"), ("wk900005", "Eisen (Metall)"), ("wk900006", "Knochen (Material)"),
            ("wk900007", "Kupferlegierung"), ("wk900008", "Ziegel (Material)"), ("wk900009", "Holzkohle"),
            ("wk900010", "Mörtel"), ("wk900011", "Pingsdorfer Ware"), ("wk900012", "Siegburger Steinzeug")]
ANSPRACHE = [("wk910001", "Wandscherbe"), ("wk910002", "Randscherbe"), ("wk910003", "Bodenscherbe"),
             ("wk910004", "Henkel"), ("wk910005", "Tierischer Überrest"), ("wk910006", "Nagel (Befestigungselement)"),
             ("wk910007", "Dachziegel"), ("wk910008", "Probe (Objekttyp)"), ("wk910009", "Münze (Tauschmittel)")]
KUERZEL = [  # Kürzel, MatNummer, AnsNummer
    ("iwws", "wk900001", "wk910001"), ("iwrs", "wk900001", "wk910002"), ("iwbs", "wk900001", "wk910003"),
    ("iwh", "wk900001", "wk910004"), ("griwws", "wk900002", "wk910001"), ("griwrs", "wk900002", "wk910002"),
    ("szgws", "wk900003", "wk910001"), ("szgrs", "wk900003", "wk910002"), ("glws", "wk900004", "wk910001"),
    ("fe", "wk900005", ""), ("fen", "wk900005", "wk910006"), ("tk", "wk900006", "wk910005"),
    ("culeg", "wk900007", ""), ("kumü", "wk900007", "wk910009"), ("dz", "wk900008", "wk910007"),
    ("hk", "wk900009", ""), ("hkp", "wk900009", "wk910008"), ("m", "wk900010", ""),
    ("pngws", "wk900011", "wk910001"), ("siegws", "wk900012", "wk910001"), ("siegbs", "wk900012", "wk910003")]
DATIERUNG = [(101, "Datierung unbekannt"), (1301, "Mittelalter"), (130501, "Hochmittelalter"),
             (1308, "Spätmittelalter"), (1309, "Spätmittelalter bis Frühneuzeit"),
             (1310, "Spätmittelalter bis Neuzeit"), (1311, "Mittelalter bis Neuzeit"), (1401, "Neuzeit"),
             (1409, "Neuzeit, 16.-18. Jh."), (1413, "Neuzeit, 17.-19. Jh."), (1416, "Neuzeit, 19.-20. Jh.")]
DAT_FOR = {"iw": 1409, "gr": 130501, "sz": 1309, "gl": 1413, "fe": 1311, "tk": 1311, "cu": 1311, "ku": 1416,
           "dz": 1311, "hk": 101, "m": 1311, "pn": 130501, "si": 1309}
KOMMENTARE = ["roter Ton, innen glasiert", "Rand ausgebogen", "Rillenverzierung", "stark verrollt",
              "hellgrauer Ton", "Salzglasur außen", "kleines Fragment", "korrodiert", "mit Henkelansatz", ""]
LEGENDE = [("0000FF", "zusammengesetzt"), (None, "Fundzettel erstellt"), ("FF0000", "Fund nicht auffindbar"),
           ("00FFFF", "Unternummern prüfen"), ("FF00FF", "zur Bestimmung"), ("F1C232", "mit Doku abgeglichen"),
           ("990000", "Position prüfen"), ("FFE599", "bestimmt"), ("E36C09", "Beschreibung korrigieren"),
           ("CC0000", "Stelle fehlt in Doku"), ("B6D7A8", "datiert")]

OKL = "ObjKuerzelliste!$A$2:$E$351"
DATL = "Datierung_Begriffsliste!$A$2:$B$300"


def k_formula(r, ref=None):
    j = ref or f"J{r}"
    return f'=IF({j}<>0,(IF(VLOOKUP({j},{OKL},3,FALSE)<>0,VLOOKUP({j},{OKL},3,FALSE),"")),"")'


def l_formula(r):
    return f'=IF(J{r}<>0,(IF(VLOOKUP(J{r},{OKL},5,FALSE)<>0,VLOOKUP(J{r},{OKL},5,FALSE),"")),"")'


def o_formula(r):
    return f'=IF(N{r}<>0,VLOOKUP(N{r},{DATL},2,FALSE),"")'


def build(path):
    rnd = random.Random(2099)
    wb = Workbook()
    ws = wb.active
    ws.title = "Fundliste"
    heads = ["Aktivitaet", "Stellennr.", "Positionsnr.", None, "Rechts", "Hoch", "Hoehe", "Anzahl", "Gewicht",
             "ObjKuerzl", "Material", "Probe (Objekttyp)", "Kommentar", "Datkode", "Datierung", "AnspracheVon",
             "Datum", "TRENNEN"]
    for c, h in enumerate(heads, 1):
        ws.cell(1, c, h).font = FONT
    ws["S1"] = '=IF((SUM(S2:S200))>0,"Kommentar zu lang!","-")'
    ws["S1"].font = BOLD_RED
    widths = {"A": 13, "B": 7, "C": 5, "D": 4, "H": 5, "J": 6, "K": 20, "L": 26, "M": 35, "N": 8, "O": 30,
              "P": 14, "Q": 11, "R": 5, "S": 11, "U": 21}
    for k, w in widths.items():
        ws.column_dimensions[k].width = w
    for k in "EFGI":
        ws.column_dimensions[k].hidden = True
    ws.freeze_panes = "A2"

    keys = [k for k, _, _ in KUERZEL]
    last = 61
    data = {}
    for r in range(2, last + 1):
        st = 101 + (r - 2) // 4
        kz = keys[(r * 7) % len(keys)]
        dat = DAT_FOR.get(kz[:2], 1311)
        data[r] = {"A": "OV_2099_0001", "B": st, "C": (r - 2) % 4 + 1, "H": rnd.randint(1, 6), "J": kz,
                   "M": KOMMENTARE[r % len(KOMMENTARE)], "N": dat}
    data[22]["J"] = "xyz"                        # unbekanntes Kürzel
    data[18]["J"] = "tk"
    data[33]["J"] = None                         # Handeintrag ohne Kürzel
    data[47]["J"] = "fe"
    for r in (40, 41, 42):                       # Herunterziehen: hochgezählt
        data[r]["A"] = f"OV_2099_{r - 38:04d}"
    for r, d in data.items():
        for col, v in d.items():
            if v not in (None, ""):
                ws[f"{col}{r}"] = v
        ws[f"L{r}"] = l_formula(r)
        ws[f"O{r}"] = o_formula(r)
        ws[f"S{r}"] = f'=IF((LEN(M{r}))>254,(LEN(M{r})-254),"")'
        if r > 2:
            ws[f"P{r}"] = f'=IF(B{r}<>0,P{r - 1},"")'
            ws[f"Q{r}"] = f'=IF(B{r}<>0,Q{r - 1},"")'
    ws["P2"] = "Erika Musterfrau"
    ws["Q2"] = datetime.datetime(2099, 3, 14)
    ws["Q2"].number_format = "DD.MM.YYYY"
    # Material: bis Zeile 34 korrekt, ab 35 um eine Zeile nach unten verrutscht
    for r in range(2, 35):
        ws[f"K{r}"] = k_formula(r)
    ws["K33"] = "Muschelschale"                  # Handeintrag (Kürzel liefert nichts)
    ws["L33"] = "Muschel"
    for r in range(36, last + 2):
        ws[f"K{r}"] = k_formula(r, f"J{r - 1}")
    ws["K48"] = "Eisen (Metall)"                 # Handeintrag, gehört eigentlich zu Zeile 47
    ws[f"O12"] = None                            # fehlende Formel
    ws["L15"] = "Wandscherbe" if data[15]["J"].endswith("ws") else "Randscherbe"   # fester Wert statt Formel
    ws["L18"] = "Kammzahn"                       # genauere Ansprache von Hand
    ws["S25"] = None                             # fehlende Formel
    ws["H28"] = l_formula(28).replace("J28", "F28")  # Formel versehentlich in „Anzahl“
    ws["P30"] = '=IF(B30<>0,#REF!,"")'           # Übertragsformel defekt
    ws[f"A{last + 2}"] = "GESAMTANZAHL"
    ws[f"H{last + 2}"] = f"=SUM(H2:H{last - 6})"  # Summe zu kurz
    for r in range(2, last + 3):
        for c in range(1, 20):
            ws.cell(r, c).font = FONT
        ws[f"J{r}"].fill = fill("F9CB9C")
        for col in "KLO":
            ws[f"{col}{r}"].fill = fill("D8D8D8")
        ws[f"N{r}"].fill = fill("D9EAD3")
        ws[f"R{r}"].fill = fill("FFFF00")
        ws[f"S{r}"].fill = fill("D8D8D8")
        ws[f"S{r}"].font = BOLD_RED
    for i, (color, text) in enumerate(LEGENDE):   # Status-Legende wie in den echten Listen
        cell = ws.cell(40 + i, 21, text)
        cell.font = FONT
        if color:
            cell.fill = fill(color)

    # Einzelfunddaten
    we = wb.create_sheet("Einzelfunddaten")
    for c, h in enumerate(["Aktivitaet", "Stellennr", "Punktnr", "Rechts", "Hoch", "Hoehe", "Gewicht",
                           "ObjKuerzel", "Material", "Ansprache", "Kommentar", "Datkode", "Datierung",
                           "AnspracheVon", "Datum"], 1):
        we.cell(1, c, h).font = FONT
    we["P1"] = '=IF((SUM(P2:P556))>0,"Kommentar zu lang!","-")'
    ef = [("kumü", 1416, "Münze, Pfennig, 20. Jh."), ("culeg", 1311, "Ring, verbogen"), ("fen", 1311, "Nagel"),
          ("kumü", 1401, "Münze, abgegriffen"), ("glws", 1413, "Flaschenscherbe"), ("xyz", 1311, "unbekannt"),
          ("culeg", 1311, "Schnalle"), ("fe", 1311, "Messerklinge")]
    for i, (kz, dat, kom) in enumerate(ef):
        r = i + 2
        we[f"A{r}"] = "OV_2099_0001" if r == 2 else f'=IF(B{r}<>0,A{r - 1},"")'
        we[f"B{r}"], we[f"C{r}"] = 101 + i, 200 + i
        if i != 3:
            we[f"D{r}"], we[f"E{r}"] = round(350000 + rnd.random() * 50, 3), round(5600000 + rnd.random() * 50, 3)
            we[f"F{r}"] = round(40 + rnd.random(), 3)
        we[f"H{r}"], we[f"K{r}"], we[f"L{r}"] = kz, kom, dat
        we[f"I{r}"] = f'=IF(H{r}<>0,(IF(VLOOKUP(H{r},{OKL},3,FALSE)<>0,VLOOKUP(H{r},{OKL},3,FALSE),"")),"")'
        we[f"J{r}"] = f'=IF(H{r}<>0,(IF(VLOOKUP(H{r},{OKL},5,FALSE)<>0,VLOOKUP(H{r},{OKL},5,FALSE),"")),"")'
        we[f"M{r}"] = f'=IF(L{r}<>0,VLOOKUP(L{r},{DATL},2,FALSE),"")'
        we[f"N{r}"] = "Max Mustermann" if r == 2 else f'=IF(B{r}<>0,N{r - 1},"")'
        we[f"P{r}"] = f'=IF((LEN(K{r}))>254,LEN(K{r}),"")'
    for r in range(1, 12):
        for c in range(1, 17):
            we.cell(r, c).font = FONT

    # ObjKuerzelliste und Begriffslisten
    wo = wb.create_sheet("ObjKuerzelliste")
    for c, h in enumerate(["ObjKuerzel", "MatNummer", "Material", "AnsNummer", "AnspracheFP"], 1):
        wo.cell(1, c, h).font = FONT
    for i, (k, mat, ans) in enumerate(KUERZEL):
        r = i + 2
        wo[f"A{r}"], wo[f"B{r}"], wo[f"D{r}"] = k, mat, ans
    for r in range(2, 352):
        wo[f"C{r}"] = f'=IF(B{r}<>"",VLOOKUP(B{r},Material_Begriffsliste!$A$2:$B$290,2,FALSE),"")'
        wo[f"E{r}"] = f'=IF(D{r}<>"",VLOOKUP(D{r},AnspracheFP_Begriffsliste!$A$2:$B$742,2,FALSE),"")'
    for name, head, rows in (("Material_Begriffsliste", ("MatNummer", "Begriff"), MATERIAL),
                             ("AnspracheFP_Begriffsliste", ("AnsNummer", "AnspracheFP"), ANSPRACHE),
                             ("Datierung_Begriffsliste", ("Datkode", "Datierung"), DATIERUNG)):
        w = wb.create_sheet(name)
        w["A1"], w["B1"], w["C1"] = head[0], head[1], "fiktives Beispiel"
        for i, (a, b) in enumerate(rows):
            w.cell(i + 2, 1, a)
            w.cell(i + 2, 2, b)
        w.freeze_panes = "A2"
    for w in wb.worksheets:
        w.freeze_panes = "A2"
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    wb.save(path)
    return path


def excel_recalc(path):
    """Unter Windows mit Excel einmal berechnen, damit die Datei Ergebniswerte enthält."""
    if sys.platform != "win32":
        return False
    p = os.path.abspath(path).replace("'", "''")
    ps = (f"$xl=New-Object -ComObject Excel.Application;$xl.Visible=$false;$xl.DisplayAlerts=$false;"
          f"try{{$wb=$xl.Workbooks.Open('{p}');$xl.CalculateFull();$wb.Save();$wb.Close($false)}}"
          f"finally{{$xl.Quit()}}")
    return subprocess.run(["powershell", "-NoProfile", "-Command", ps]).returncode == 0


if __name__ == "__main__":
    out = sys.argv[1] if len(sys.argv) > 1 else DEFAULT
    build(out)
    print(out, "– mit Excel berechnet" if excel_recalc(out) else "– ohne Excel (Werte beim ersten Öffnen)")
