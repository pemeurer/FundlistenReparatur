# -*- coding: utf-8 -*-
# SPDX-License-Identifier: GPL-3.0-or-later
"""Erzeugt aus einer Fundliste eine LEERE Vorlage mit eingebauter Prüfung.

Übernommen werden Aufbau, Formatierung, Status-Legende und alle Nachschlagelisten
(ObjKuerzelliste, Begriffslisten). Die Fundeinträge werden entfernt. Neu dazu:

* Spalte „Prüfung“ mit Begründung je Zeile (FEHLER: … / HINWEIS: …)
* rote bzw. pfirsichfarbene Markierung der betroffenen Zellen (bedingte Formatierung)
* Eingabehilfen und Warnmeldungen beim Eintippen (Datenüberprüfung)
* vorbereitete Formeln für alle Zeilen, erweiterte Nachschlagebereiche
* Blatt „Anleitung“ mit Erklärung, Beispielzeile und Übersicht

Robustheit: Alle Nachschlage- und Prüfformeln lesen „ihre eigene Zeile“ über
INDEX($X:$X;ZEILE()). Wird eine Zelle eingefügt/gelöscht (der Fehler, der die alten
Listen verrutschen ließ), eine ganze Zeile gelöscht oder sortiert, rechnen sie weiter
mit der richtigen Zeile. Übertragsformeln (AnspracheVon/Datum) sind löschfest.

Aufruf:  python fl_vorlage.py QUELLE.xlsx ZIEL.xlsx
"""
from __future__ import annotations

import copy
import os
import subprocess
import sys
import tempfile
from collections import Counter

from openpyxl import load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

FUND_LAST = 8001            # Fundliste: Zeilen 2 … 8001 vorbereitet
EF_LAST = 556               # Einzelfunddaten: wie Original (Hinweis „500 Zeilen“ in Zeile 557)
OK_LAST = 1000              # ObjKuerzelliste: Formeln bis Zeile 1000
COUNT_TO = 20000            # bis hierhin werden Zeilen ohne Prüfformeln gezählt
OKL = "ObjKuerzelliste!$A$2:$E$1000"
OKKEYS = "ObjKuerzelliste!$A$2:$A$1000"
DATL = "Datierung_Begriffsliste!$A$2:$B$1000"
DATKEYS = "Datierung_Begriffsliste!$A$2:$A$1000"
MATL = "Material_Begriffsliste!$A$2:$B$1000"
ANSL = "AnspracheFP_Begriffsliste!$A$2:$B$2000"
DMIN, DMAX = "DATE(1990,1,1)", "DATE(2100,12,31)"

FONT = "Verdana"
F_ERR_FILL, F_ERR_FONT = "FFC7CE", "9C0006"   # hellrot / dunkelrot
F_HIN_FILL, F_HIN_FONT = "FCE4D6", "974706"   # pfirsich / braun (kollidiert nicht mit der Status-Legende)
F_OK_FILL, F_OK_FONT = "C6EFCE", "006100"     # grün

DXF_ERR = DifferentialStyle(font=Font(color=F_ERR_FONT, bold=True),
                            fill=PatternFill("solid", start_color=F_ERR_FILL, end_color=F_ERR_FILL))
DXF_HIN = DifferentialStyle(font=Font(color=F_HIN_FONT),
                            fill=PatternFill("solid", start_color=F_HIN_FILL, end_color=F_HIN_FILL))
DXF_OK = DifferentialStyle(font=Font(color=F_OK_FONT, bold=True),
                           fill=PatternFill("solid", start_color=F_OK_FILL, end_color=F_OK_FILL))


# --------------------------------------------------------------------------- Formelbausteine
def q(text):
    """Text als Excel-Zeichenkette."""
    return '"' + text.replace('"', '""') + '"'


def T(text):
    return ("t", text)


def msg(level, *parts):
    """Meldungsbaustein ' | FEHLER: …' – parts: Excel-Ausdrücke oder T("Text")."""
    out = [q(f" | {level}: ")]
    for p in parts:
        out.append(q(p[1]) if isinstance(p, tuple) else p)
    return "&".join(out)


def R(col):
    """Zelle dieser Zeile – unabhängig davon, ob Zellen verschoben wurden."""
    return f"INDEX(${col}:${col},ROW())"


def PREV(col, r):
    """Zelle der Zeile darüber: letztes Element von $X$1:X(r-1). Der Bereich passt sich beim
    Löschen (schrumpft) und Einfügen von Zeilen (bleibt oberhalb) an – kein #BEZUG!."""
    rng = f"${col}$1:{col}{r - 1}"
    return f"INDEX({rng},ROWS({rng}))"


def blank(x):
    return f'TRIM({x}&"")=""'


def blank0(x):
    return f'OR(TRIM({x}&"")="",{x}&""="0")'


def valid(s):
    return f'AND({s}<>"",LEFT({s},1)<>"#")'


def safe(piece, name):
    return f'IFERROR({piece},{q(" | FEHLER: Prüfung „" + name + "“ nicht möglich (Fehlerwert in der Zeile)")})'


def assemble(has, pieces):
    body = "&".join(pieces)
    return (f'=IFERROR(IF({has},MID({body},4,2000),""),'
            f'{q("FEHLER: Prüfung nicht möglich – Fehlerwert in einer Eingabezelle")})')


# --------------------------------------------------------------------------- Hilfsspalten
def soll_kuerzel(keycol, col, numcol):
    """Sollwert aus der ObjKuerzelliste.  Kennungen: #PLATZHALTER (? * ~ im Kürzel),
    #FEHLT (Kürzel nicht in der Liste), #LISTE (Listeneintrag fehlerhaft)."""
    j = R(keycol)
    v = f"VLOOKUP({j},{OKL},{col},FALSE)"
    num = f"VLOOKUP({j},{OKL},{numcol},FALSE)"
    return (f'=IF({blank(j)},"",'
            f'IF(OR(ISNUMBER(FIND("*",{j})),ISNUMBER(FIND("?",{j})),ISNUMBER(FIND("~",{j}))),"#PLATZHALTER",'
            f'IF(ISNA(MATCH({j},{OKKEYS},0)),"#FEHLT",'
            f'IFERROR(IF(AND(TRIM({v}&"")="",TRIM({num}&"")<>""),"#LISTE",TRIM({v}&"")),"#LISTE"))))')


def soll_dat(keycol):
    n = R(keycol)
    return (f'=IF({blank(n)},"",IF(ISNA(MATCH({n},{DATKEYS},0)),"#FEHLT",'
            f'IFERROR(TRIM(VLOOKUP({n},{DATL},2,FALSE)&""),"#LISTE")))')


def ist(col):
    return f'=IFERROR(TRIM({R(col)}&""),"#NV")'


def formel_status(cols):
    """z. B. „KLO“ = alle drei Spalten Formeln, „-LO“ = erste fest, „?“ = unbekannt (Excel 2010)."""
    parts = "&".join(f'IF(_xlfn.ISFORMULA({R(c)}),"{c}","-")' for c in cols)
    return f'=IFERROR({parts},"?")'


# --------------------------------------------------------------------------- Prüfbausteine
def chk_number(x, name, required=True, minimum=None, level_nan="HINWEIS", level_range="HINWEIS"):
    missing = msg("FEHLER", T(name + " fehlt")) if required else '""'
    nan = msg(level_nan, T(name + " „"), x, T("“ ist keine Zahl"))
    if minimum is None:
        return f'IF({blank(x)},{missing},IF(ISNUMBER({x}),"",{nan}))'
    bad = msg(level_range, T(name + " „"), x, T(f"“ ist keine ganze Zahl ab {minimum}"))
    return (f'IF({blank(x)},{missing},IF(ISNUMBER({x}),'
            f'IF(AND({x}>={minimum},{x}=INT({x})),"",{bad}),{nan}))')


def chk_key(j, aa, ab, name):
    return (f'IF({blank(j)},{msg("FEHLER", T(name + " fehlt"))},'
            f'IF({aa}="#FEHLT",{msg("FEHLER", T(name + " „"), j, T("“ steht nicht in der ObjKuerzelliste"))}'
            f'&IF({j}&""<>TRIM({j}&""),{q(" (Leerzeichen im Kürzel?)")},""),'
            f'IF({aa}="#PLATZHALTER",{msg("FEHLER", T(name + " „"), j, T("“ enthält ? oder * – bitte ein Kürzel aus der Liste eintragen (Unsicherheit im Kommentar vermerken)"))},'
            f'IF(OR({aa}="#LISTE",{ab}="#LISTE"),{msg("FEHLER", T("Eintrag „"), j, T("“ in der ObjKuerzelliste ist fehlerhaft (MatNummer/AnsNummer oder fehlende Formel) – siehe dort Spalte F"))},""))))')


def chk_lookup(ist_ref, soll_ref, ah, pos, name, keyname, manual_level):
    fm = f"MID({ah},{pos},1)"
    lt = T("“ statt „")
    if manual_level == "FEHLER":
        manual = msg("FEHLER", T(name + " „"), ist_ref, T("“ passt nicht zum " + keyname + " (lt. Liste: „"), soll_ref, T("“)"))
        unknown = msg("FEHLER", T(name + " „"), ist_ref, T("“ passt nicht zum " + keyname + " (lt. Liste: „"), soll_ref,
                      T("“) – Formel verrutscht oder von Hand überschrieben"))
    else:
        manual = msg("HINWEIS", T(name + " „"), ist_ref, T("“ weicht vom " + keyname + " ab (lt. Liste: „"), soll_ref, T("“)"))
        unknown = msg("HINWEIS", T(name + " „"), ist_ref, T("“ weicht vom " + keyname + " ab (lt. Liste: „"), soll_ref,
                      T("“) – genauere Angabe von Hand oder verrutschte Formel?"))
    missing = msg("FEHLER", T(name + " fehlt (lt. " + keyname + ": „"), soll_ref, T("“) – Formel gelöscht?"))
    formula = msg("FEHLER", T("Formel in " + name + " verweist auf eine andere Zeile („"), ist_ref, lt, soll_ref, T("“)"))
    return (f'IF(NOT({valid(soll_ref)}),"",IF({ist_ref}={soll_ref},"",IF({ist_ref}="",{missing},'
            f'IF({ah}="?",{unknown},IF({fm}="-",{manual},{formula})))))')


def chk_manual_equal(ist_ref, soll_ref, ah, pos, name):
    return (f'IF(AND({valid(soll_ref)},{ist_ref}={soll_ref},MID({ah},{pos},1)="-"),'
            f'{msg("HINWEIS", T(name + " ist von Hand eingetragen statt per Formel"))},"")')


def chk_datkode(n, ac):
    return (f'IF({blank(n)},{msg("HINWEIS", T("Datkode fehlt (falls unbekannt: 101 = Datierung unbekannt)"))},'
            f'IF({ac}="#FEHLT",{msg("FEHLER", T("Datkode „"), n, T("“ steht nicht in der Datierung_Begriffsliste"))}'
            f'&IF(AND(ISTEXT({n}),ISNUMBER(--{n})),{q(" (als Text statt Zahl eingegeben)")},""),'
            f'IF({ac}="#LISTE",{msg("FEHLER", T("Datkode „"), n, T("“: Eintrag in der Datierung_Begriffsliste ist fehlerhaft"))},"")))')


def chk_comment(m):
    return f'IF(LEN({m})>254,{msg("FEHLER", T("Kommentar ist "), f"(LEN({m})-254)", T(" Zeichen zu lang (max. 254)"))},"")'


def validdate(x):
    return f"AND(ISNUMBER({x}),{x}>={DMIN},{x}<={DMAX})"


def chk_carry(col, r, name, header, is_date=False):
    """Übertragsspalte (Wert aus der Zeile darüber). Gemeldet wird nur die Zeile, in der ein
    Problem beginnt – die Folgezeilen erben es über die Formel."""
    x = R(col)
    if r == 2:
        err_origin, blank_origin, bad_origin, head_origin = "TRUE", "TRUE", "TRUE", "TRUE"
    else:
        prev = PREV(col, r)
        prev_data = PREV("AD", r)
        err_origin = f"NOT(ISERROR({prev}))"
        blank_origin = f'OR(NOT(IFERROR({prev_data}=TRUE,FALSE)),NOT(IFERROR({blank0(prev)},TRUE)))'
        bad_prev = f'IF(ISERROR({prev}),FALSE,AND(NOT({blank0(prev)}),NOT({validdate(prev)})))'
        bad_origin = f"NOT({bad_prev})"
        head_origin = f'NOT(IFERROR(TRIM({prev}&"")="{header}",FALSE))'
    err = msg("FEHLER", T(name + " zeigt einen Fehlerwert (Übertragsformel defekt) – hier neu eintragen, "
                             "das gilt dann auch für die folgenden Zeilen"))
    head = msg("FEHLER", T(name + " zeigt die Spaltenüberschrift (nach dem Sortieren?) – bitte neu eintragen"))
    miss = msg("HINWEIS", T(name + " fehlt – bitte eintragen (wird automatisch nach unten übernommen)"))
    tail = '""'
    if is_date:
        nodate = msg("HINWEIS", T("Datum „"), x, T("“ ist kein gültiges Datum (TT.MM.JJJJ, ab 1990)"))
        tail = f'IF({validdate(x)},"",IF({bad_origin},{nodate},""))'
    return (f'IF(ISERROR({x}),IF({err_origin},{err},""),'
            f'IF(TRIM({x}&"")="{header}",IF({head_origin},{head},""),'
            f'IF({blank0(x)},IF({blank_origin},{miss},""),{tail})))')


def _core(ref):
    x = f'UPPER({ref}&"")'
    for ch in ("_", " ", "/", "-", "."):
        x = f'SUBSTITUTE({x},"{ch}","")'
    return x


def chk_activity(r, carry=False):
    a, first = R("A"), "INDEX($A:$A,2)"
    spelling = msg("HINWEIS", T("Aktivität „"), a, T("“ anders geschrieben als in Zeile 2 („"), first, T("“)"))
    number = msg("HINWEIS", T("Aktivität „"), a, T("“ hat eine andere Nummer als Zeile 2 („"), first,
                 T("“) – beim Herunterziehen hochgezählt?"))
    miss = msg("HINWEIS", T("Aktivität fehlt" + (" – bitte eintragen (wird nach unten übernommen)" if carry else "")))
    if r == 2:
        return f'IF({blank(a)},{miss},"")'
    differs = f'AND(NOT({blank(first)}),TRIM({a}&"")<>TRIM({first}&""))'
    diff = f'IF({_core(a)}={_core(first)},{spelling},{number})'
    if not carry:
        return f'IF({blank(a)},{miss},IF({differs},{diff},""))'
    prev = PREV("A", r)
    err = msg("FEHLER", T("Aktivität zeigt einen Fehlerwert (Übertragsformel defekt) – hier neu eintragen"))
    blank_origin = f'OR(NOT(IFERROR({PREV("AD", r)}=TRUE,FALSE)),NOT(IFERROR({blank(prev)},TRUE)))'
    changed = f'TRIM({a}&"")<>IFERROR(TRIM({prev}&""),"")'
    return (f'IF(ISERROR({a}),IF(NOT(ISERROR({prev})),{err},""),'
            f'IF({blank(a)},IF({blank_origin},{miss},""),IF(AND({differs},{changed}),{diff},"")))')


# --------------------------------------------------------------------------- Zeilenformeln
def lookup_formula(keycol, table, col):
    j = R(keycol)
    return (f'=IF({j}<>0,(IF(VLOOKUP({j},{table},{col},FALSE)<>0,'
            f'VLOOKUP({j},{table},{col},FALSE),"")),"")')


def carry_formula(col, r):
    p = PREV(col, r)
    return f'=IF(OR(ROW()<3,{blank(R("B"))}),"",IF(TRIM({p}&"")="","",{p}))'


def fund_formulas(r):
    """Fundliste: Formeln einer Zeile (Spalte -> Formel)."""
    ah = f"AH{r}"
    pieces = [
        safe(chk_number(R("B"), "Stellennr.", minimum=0), "Stellennr."),
        safe(chk_number(R("C"), "Positionsnr.", minimum=0), "Positionsnr."),
        safe(chk_number(R("H"), "Anzahl", minimum=1, level_nan="FEHLER", level_range="FEHLER"), "Anzahl"),
        safe(chk_key(R("J"), f"AA{r}", f"AB{r}", "ObjKuerzl"), "ObjKuerzl"),
        safe(chk_lookup(f"AE{r}", f"AA{r}", ah, 1, "Material", "Kürzel", "FEHLER"), "Material"),
        safe(chk_lookup(f"AF{r}", f"AB{r}", ah, 2, "Ansprache", "Kürzel", "HINWEIS"), "Ansprache"),
        safe(chk_datkode(R("N"), f"AC{r}"), "Datkode"),
        safe(chk_lookup(f"AG{r}", f"AC{r}", ah, 3, "Datierung", "Datkode", "FEHLER"), "Datierung"),
        safe(chk_comment(R("M")), "Kommentar"),
        f"AI{r}&AJ{r}",
        safe(chk_manual_equal(f"AE{r}", f"AA{r}", ah, 1, "Material"), "Material"),
        safe(chk_manual_equal(f"AG{r}", f"AC{r}", ah, 3, "Datierung"), "Datierung"),
        f"AK{r}",
    ]
    f = {
        "AI": "=" + safe(chk_carry("P", r, "AnspracheVon", "AnspracheVon"), "AnspracheVon"),
        "AJ": "=" + safe(chk_carry("Q", r, "Datum", "Datum", is_date=True), "Datum"),
        "AK": "=" + safe(chk_activity(r), "Aktivität"),
        "K": lookup_formula("J", OKL, 3),
        "L": lookup_formula("J", OKL, 5),
        "O": f'=IF({R("N")}<>0,VLOOKUP({R("N")},{DATL},2,FALSE),"")',
        "S": f'=IF((LEN({R("M")}))>254,(LEN({R("M")})-254),"")',
        "T": assemble(f"AD{r}=TRUE", pieces),
        "AA": soll_kuerzel("J", 3, 2),
        "AB": soll_kuerzel("J", 5, 4),
        "AC": soll_dat("N"),
        "AD": f'=IFERROR(LEN({R("B")}&{R("C")}&{R("H")}&{R("J")}&{R("M")}&{R("N")})>0,TRUE)',
        "AE": ist("K"), "AF": ist("L"), "AG": ist("O"),
        "AH": formel_status("KLO"),
    }
    if r > 2:
        f["P"] = carry_formula("P", r)
        f["Q"] = carry_formula("Q", r)
    return f


def ef_formulas(r):
    """Einzelfunddaten: Formeln einer Zeile."""
    ah = f"AH{r}"
    d, e, fz = R("D"), R("E"), R("F")
    coords = (f'IF(AND({blank(d)},{blank(e)},{blank(fz)}),'
              f'{msg("HINWEIS", T("Koordinaten (Rechts/Hoch/Hoehe) fehlen"))},'
              f'IF(OR(NOT(ISNUMBER({d})),NOT(ISNUMBER({e})),NOT(ISNUMBER({fz}))),'
              f'{msg("HINWEIS", T("Koordinaten unvollständig oder keine Zahl"))},""))')
    pieces = [
        safe(chk_number(R("B"), "Stellennr.", minimum=0), "Stellennr."),
        safe(chk_number(R("C"), "Punktnr.", minimum=0), "Punktnr."),
        safe(coords, "Koordinaten"),
        safe(chk_number(R("G"), "Gewicht", required=False), "Gewicht"),
        safe(chk_key(R("H"), f"AA{r}", f"AB{r}", "ObjKuerzel"), "ObjKuerzel"),
        safe(chk_lookup(f"AE{r}", f"AA{r}", ah, 1, "Material", "Kürzel", "FEHLER"), "Material"),
        safe(chk_lookup(f"AF{r}", f"AB{r}", ah, 2, "Ansprache", "Kürzel", "HINWEIS"), "Ansprache"),
        safe(chk_datkode(R("L"), f"AC{r}"), "Datkode"),
        safe(chk_lookup(f"AG{r}", f"AC{r}", ah, 3, "Datierung", "Datkode", "FEHLER"), "Datierung"),
        safe(chk_comment(R("K")), "Kommentar"),
        f"AI{r}&AJ{r}",
        safe(chk_manual_equal(f"AE{r}", f"AA{r}", ah, 1, "Material"), "Material"),
        safe(chk_manual_equal(f"AG{r}", f"AC{r}", ah, 3, "Datierung"), "Datierung"),
        f"AK{r}",
    ]
    f = {
        "AI": "=" + safe(chk_carry("N", r, "AnspracheVon", "AnspracheVon"), "AnspracheVon"),
        "AJ": "=" + safe(chk_carry("O", r, "Datum", "Datum", is_date=True), "Datum"),
        "AK": "=" + safe(chk_activity(r, carry=True), "Aktivität"),
        "I": lookup_formula("H", OKL, 3),
        "J": lookup_formula("H", OKL, 5),
        "M": f'=IF({R("L")}<>0,VLOOKUP({R("L")},{DATL},2,FALSE),"")',
        "P": f'=IF((LEN({R("K")}))>254,LEN({R("K")}),"")',
        "Q": assemble(f"AD{r}=TRUE", pieces),
        "AA": soll_kuerzel("H", 3, 2),
        "AB": soll_kuerzel("H", 5, 4),
        "AC": soll_dat("L"),
        "AD": f'=IFERROR(LEN({R("B")}&{R("C")}&{R("H")}&{R("K")}&{R("L")})>0,TRUE)',
        "AE": ist("I"), "AF": ist("J"), "AG": ist("M"),
        "AH": formel_status("IJM"),
    }
    if r > 2:
        f["A"] = carry_formula("A", r)
        f["N"] = carry_formula("N", r)
        f["O"] = carry_formula("O", r)
    return f


def ok_formulas(r):
    """ObjKuerzelliste: Formeln einer Zeile."""
    a, b, c, d, e = R("A"), R("B"), R("C"), R("D"), R("E")
    has = f'({a}&{b}&{d})<>""'
    keys = f"$A$2:$A${OK_LAST}"
    same = (f'COUNTIFS({keys},{a},$B$2:$B${OK_LAST},{b}&"",$D$2:$D${OK_LAST},{d}&"")'
            f'=COUNTIF({keys},{a})')
    pieces = [
        safe(f'IF({blank(a)},{msg("FEHLER", T("Kürzel fehlt"))},"")', "Kürzel"),
        safe(f'IF(OR(ISNUMBER(FIND("*",{a})),ISNUMBER(FIND("?",{a})),ISNUMBER(FIND("~",{a}))),'
             f'{msg("FEHLER", T("Kürzel darf kein ? oder * enthalten"))},'
             f'IF(AND(NOT({blank(a)}),COUNTIF({keys},{a})>1),IF({same},'
             f'{msg("HINWEIS", T("Kürzel „"), a, T("“ steht doppelt (gleicher Inhalt)"))},'
             f'{msg("FEHLER", T("Kürzel „"), a, T("“ kommt mehrfach mit unterschiedlichem Inhalt vor – es zählt nur der erste Eintrag"))}),""))',
             "doppelt"),
        safe(f'IF({a}&""<>TRIM({a}&""),{msg("FEHLER", T("Kürzel enthält Leerzeichen am Anfang/Ende"))},"")', "Leerzeichen"),
        safe(f'IF({blank(b)},"",IF(ISERROR({c}),'
             f'{msg("FEHLER", T("MatNummer „"), b, T("“ steht nicht in der Material_Begriffsliste"))},'
             f'IF({blank(c)},{msg("FEHLER", T("Material fehlt – Formel in Spalte C fehlt (Zeile eingefügt?): aus einer Nachbarzeile kopieren"))},"")))',
             "MatNummer"),
        safe(f'IF({blank(d)},"",IF(ISERROR({e}),'
             f'{msg("FEHLER", T("AnsNummer „"), d, T("“ steht nicht in der AnspracheFP_Begriffsliste"))},'
             f'IF({blank(e)},{msg("FEHLER", T("Ansprache fehlt – Formel in Spalte E fehlt (Zeile eingefügt?): aus einer Nachbarzeile kopieren"))},"")))',
             "AnsNummer"),
    ]
    return {
        "C": f'=IF({b}<>"",VLOOKUP({b},{MATL},2,FALSE),"")',
        "E": f'=IF({d}<>"",VLOOKUP({d},{ANSL},2,FALSE),"")',
        "F": assemble(has, pieces),
    }


# --------------------------------------------------------------------------- Hilfen
def common_styles(ws, first, last, maxcol):
    """Häufigste Zellformatierung je Spalte."""
    out = {}
    for c in range(1, maxcol + 1):
        cnt, ref = Counter(), {}
        for r in range(first, last + 1):
            st = ws.cell(r, c)._style
            k = tuple(st) if st is not None else None
            cnt[k] += 1
            ref.setdefault(k, st)
        if cnt:
            best = ref[cnt.most_common(1)[0][0]]
            out[c] = copy.copy(best) if best is not None else None
    return out


def header_cell(ws, ref, value, width=None, col=None):
    cell = ws[ref]
    cell.value = value
    cell.font = Font(name=FONT, size=9, bold=True)
    cell.fill = PatternFill("solid", start_color="D8D8D8", end_color="D8D8D8")
    cell.alignment = Alignment(horizontal="left", vertical="center")
    if width and col:
        ws.column_dimensions[col].width = width


def body_style(cell):
    cell.font = Font(name=FONT, size=9)
    cell.alignment = Alignment(horizontal="left", vertical="center")


def add_rule(ws, rng, formula, dxf, stop=False):
    rule = FormulaRule(formula=[formula], stopIfTrue=stop)
    rule.dxf = dxf
    ws.conditional_formatting.add(rng, rule)


def add_dv(ws, rng, allow_blank=True, **kw):
    kw.setdefault("showErrorMessage", True)
    kw.setdefault("showInputMessage", True)
    dv = DataValidation(allow_blank=allow_blank, **kw)
    for part in rng.split():
        dv.add(part)
    ws.add_data_validation(dv)
    return dv


def set_col_width(ws, col_letter, width, hidden=False):
    """Breite nur für diese eine Spalte setzen (Spaltengruppen aus dem Original aufteilen)."""
    from openpyxl.utils import column_index_from_string, get_column_letter
    idx = column_index_from_string(col_letter)
    for key, dim in list(ws.column_dimensions.items()):
        if dim.min and dim.max and dim.min <= idx <= dim.max and dim.min != dim.max:
            lo, hi, w = dim.min, dim.max, dim.width
            dim.min = dim.max = column_index_from_string(key)
            for i in range(lo, hi + 1):
                L = get_column_letter(i)
                if L != key:
                    ws.column_dimensions[L].width = w
    d = ws.column_dimensions[col_letter]
    d.width = width
    d.hidden = hidden


def header_count_formula(col, last, extra_missing=None):
    base = (f'"Prüfung – Zeilen mit Fehlern: "&COUNTIF({col}2:{col}{last},"*FEHLER:*")'
            f'&" · mit Hinweisen: "&COUNTIF({col}2:{col}{last},"*HINWEIS:*")')
    if extra_missing:
        base += (f'&IFERROR(IF({extra_missing}>0," · OHNE PRÜFFORMELN: "&{extra_missing}'
                 f'&" Zeile(n) (rot) – Formeln aus einer Nachbarzeile kopieren",""),"")')
    return "=" + base


def missing_formula_count(inputs, helper):
    lens = "&".join(f"{c}2:{c}{COUNT_TO}" for c in inputs)
    return f"SUMPRODUCT((LEN({lens})>0)*ISBLANK({helper}2:{helper}{COUNT_TO}))"


def reset_rows(ws, first, last):
    for r in range(first, last + 1):
        if r in ws.row_dimensions:
            ws.row_dimensions[r].height = None


# --------------------------------------------------------------------------- bedingte Formatierung
def lookup_rules(ws, rng, soll, ist_col, ah_pos, manual_is_error):
    s, i, ah = R(soll), R(ist_col), R("AH")
    fm = f"MID({ah},{ah_pos},1)"
    mismatch = f"AND({valid(s)},{i}<>{s})"
    if manual_is_error:
        add_rule(ws, rng, mismatch, DXF_ERR, stop=True)
    else:
        add_rule(ws, rng, f'AND({valid(s)},{i}<>{s},OR({i}="",AND({ah}<>"?",{fm}<>"-")))', DXF_ERR, stop=True)
        add_rule(ws, rng, mismatch, DXF_HIN, stop=True)
    add_rule(ws, rng, f'AND({valid(s)},{i}={s},{fm}="-")', DXF_HIN)


def number_rules(ws, rng, col, has, minimum, required=True, nan_is_error=False):
    x = R(col)
    if required:
        add_rule(ws, rng, f"AND({has},{blank(x)})", DXF_ERR, stop=True)
    if minimum is None:
        bad = f"AND(NOT({blank(x)}),NOT(ISNUMBER({x})))"
    else:
        bad = f"AND(NOT({blank(x)}),IF(ISNUMBER({x}),OR({x}<{minimum},{x}<>INT({x})),TRUE))"
    add_rule(ws, rng, f"AND({has},{bad})", DXF_ERR if nan_is_error else DXF_HIN)


def carry_rules(ws, rng, col, header, is_date=False):
    x = R(col)
    add_rule(ws, rng, f'OR(ISERROR({x}),IFERROR(TRIM({x}&"")="{header}",FALSE))', DXF_ERR, stop=True)
    if is_date:
        add_rule(ws, rng, f'IF(ISERROR({x}),FALSE,AND(NOT({blank0(x)}),NOT({validdate(x)})))', DXF_HIN)


def check_column_rules(ws, rng, col, header_ref, last, missing_count):
    add_rule(ws, rng, f'ISNUMBER(SEARCH("FEHLER:",{R(col)}))', DXF_ERR, stop=True)
    add_rule(ws, rng, f'ISNUMBER(SEARCH("HINWEIS:",{R(col)}))', DXF_HIN)
    add_rule(ws, header_ref, f'OR(COUNTIF(${col}$2:${col}${last},"*FEHLER:*")>0,IFERROR({missing_count},0)>0)',
             DXF_ERR, stop=True)
    add_rule(ws, header_ref, f'COUNTIF(${col}$2:${col}${last},"*HINWEIS:*")>0', DXF_HIN, stop=True)
    add_rule(ws, header_ref, "TRUE", DXF_OK)


# --------------------------------------------------------------------------- Blätter
HELPERS = (("AA", "Prüfhilfe: Soll-Material"), ("AB", "Prüfhilfe: Soll-Ansprache"),
           ("AC", "Prüfhilfe: Soll-Datierung"), ("AD", "Prüfhilfe: Zeile befüllt"),
           ("AE", "Prüfhilfe: Ist-Material"), ("AF", "Prüfhilfe: Ist-Ansprache"),
           ("AG", "Prüfhilfe: Ist-Datierung"), ("AH", "Prüfhilfe: Formeln (K/L/O)"),
           ("AI", "Prüfhilfe: Meldung AnspracheVon"), ("AJ", "Prüfhilfe: Meldung Datum"),
           ("AK", "Prüfhilfe: Meldung Aktivität"))


def build_fundliste(ws):
    last = FUND_LAST
    styles = common_styles(ws, 2, min(ws.max_row, 5449), 20)
    for c in (1, 2, 3):          # A–C ohne Statusfarbe (F1C232 = „mit Doku abgeglichen“)
        cell = ws.cell(2, c)
        cell._style = copy.copy(styles[c])
        cell.fill = PatternFill(fill_type=None)
        styles[c] = copy.copy(cell._style)
    legend = {(r, c): (ws.cell(r, c).value, copy.copy(ws.cell(r, c)._style))
              for r in range(40, 51) for c in (21, 22)}
    for row in ws.iter_rows(min_row=2, max_row=max(ws.max_row, last + 3)):
        for cell in row:
            cell.value = None
    reset_rows(ws, 2, max(ws.max_row, last + 3))
    for r in range(2, last + 1):
        for c, st in styles.items():
            ws.cell(r, c)._style = copy.copy(st)
    for (r, c), (v, st) in legend.items():
        ws.cell(r, c).value = v
        ws.cell(r, c)._style = st
    for r in range(2, last + 1):
        for col, f in fund_formulas(r).items():
            ws[f"{col}{r}"].value = f
        for col in ("T",) + tuple(h for h, _ in HELPERS):
            body_style(ws[f"{col}{r}"])
    # Kopfzeile, Hilfsspalten, Ende, Summe
    missing = missing_formula_count(("B", "J", "N"), "AD")
    ws["S1"].value = f'=IF((SUM(S2:S{last}))>0,"Kommentar zu lang!","-")'
    header_cell(ws, "T1", header_count_formula("T", last, missing))
    set_col_width(ws, "T", 75)
    set_col_width(ws, "N", 8.5)   # sechsstellige Datkodes (z. B. 130501) sonst „####“
    for col, text in HELPERS:
        header_cell(ws, f"{col}1", text)
        set_col_width(ws, col, 22, hidden=True)
    end = last + 1
    ws[f"A{end}"].value = ("▲ Ende der vorbereiteten Zeilen – für weitere Zeilen die letzte Zeile kopieren und "
                           "darunter einfügen (Formeln werden mitkopiert)")
    ws[f"A{end}"].font = Font(name=FONT, size=9, italic=True, color="7F7F7F")
    s = last + 2
    ws[f"A{s}"].value = "GESAMTANZAHL"
    ws[f"A{s}"].font = Font(name=FONT, size=9, bold=True)
    ws[f"H{s}"].value = f"=SUM(H2:H{last})"
    ws[f"H{s}"].font = Font(name=FONT, size=9, bold=True)
    ws[f"H{s}"].number_format = "0"

    # Datenüberprüfung
    ws.data_validations.dataValidation = []
    add_dv(ws, f"D1 D2:D{last}", type="list", formula1='"Unternr"', showInputMessage=False)  # wie im Original
    rng = lambda c: f"{c}2:{c}{last}"
    add_dv(ws, rng("J"), allow_blank=False, type="list", formula1="Liste_ObjKuerzel", errorStyle="warning",
           promptTitle="ObjKuerzl", prompt="Objektkürzel aus der ObjKuerzelliste (Pfeil = Auswahlliste). "
                                            "Material und Ansprache werden automatisch ergänzt.",
           errorTitle="Unbekanntes Kürzel", error="Dieses Kürzel steht nicht in der ObjKuerzelliste. "
                                                   "Trotzdem übernehmen? (Die Zeile wird dann rot markiert.)")
    dvn = add_dv(ws, rng("N"), allow_blank=False, type="list", formula1="Liste_Datkode", errorStyle="warning",
                 promptTitle="Datkode", prompt="Zahl aus der Datierung_Begriffsliste, z. B. 1413 = Neuzeit, "
                                               "17.-19. Jh. Die Datierung wird automatisch ergänzt.",
                 errorTitle="Unbekannter Datkode", error="Dieser Datkode steht nicht in der "
                                                         "Datierung_Begriffsliste. Trotzdem übernehmen?")
    dvn.showDropDown = True  # openpyxl: True = Auswahlpfeil ausblenden (lange Zahlenliste wäre unhandlich)
    for col, name in (("B", "Stellennr."), ("C", "Positionsnr.")):
        add_dv(ws, rng(col), type="whole", operator="greaterThanOrEqual", formula1="0", errorStyle="warning",
               promptTitle=name, prompt=f"{name} (ganze Zahl).", errorTitle=name,
               error=f"{name} sollte eine ganze Zahl ab 0 sein. Trotzdem übernehmen?")
    add_dv(ws, rng("H"), type="whole", operator="greaterThanOrEqual", formula1="1", errorStyle="warning",
           promptTitle="Anzahl", prompt="Anzahl der Fundstücke (ganze Zahl ab 1).",
           errorTitle="Anzahl", error="Die Anzahl muss eine ganze Zahl ab 1 sein. Trotzdem übernehmen?")
    add_dv(ws, rng("M"), type="textLength", operator="lessThanOrEqual", formula1="254", errorStyle="warning",
           promptTitle="Kommentar", prompt="Höchstens 254 Zeichen.",
           errorTitle="Kommentar zu lang", error="Der Kommentar ist länger als 254 Zeichen. Trotzdem übernehmen?")
    add_dv(ws, rng("Q"), type="date", operator="between", formula1=DMIN, formula2=DMAX, errorStyle="warning",
           promptTitle="Datum", prompt="Datum der Ansprache, z. B. 18.11.2026. Wird nach unten übernommen.",
           errorTitle="Datum", error="Das ist kein gültiges Datum (ab 1990). Trotzdem übernehmen?")
    for col, helper, what, src in (("K", "AA", "Das Material", "Kürzel"), ("L", "AB", "Die Ansprache", "Kürzel"),
                                   ("O", "AC", "Die Datierung", "Datkode")):
        add_dv(ws, rng(col), type="custom", formula1=f'OR({R(helper)}="",LEFT({R(helper)},1)="#")',
               errorStyle="warning", promptTitle="Wird automatisch ausgefüllt",
               prompt=f"{what} wird aus dem {src} ermittelt (Formel). Bitte nicht überschreiben.",
               errorTitle="Automatische Spalte",
               error=f"{what} wird automatisch aus dem {src} ermittelt. Wenn Sie hier von Hand etwas eintragen, "
                     f"passt es womöglich nicht mehr zum {src} (die Zelle wird dann markiert). Trotzdem überschreiben?")

    # Markierungen
    has = f'{R("AD")}=TRUE'
    add_rule(ws, f"A2:T{last}", f'AND(LEN({R("B")}&{R("J")}&{R("N")})>0,OR({R("AD")}="",'
                                 f'IFERROR(NOT(_xlfn.ISFORMULA({R("T")})),FALSE)))', DXF_ERR, stop=True)
    number_rules(ws, rng("B"), "B", has, 0)
    number_rules(ws, rng("C"), "C", has, 0)
    number_rules(ws, rng("H"), "H", has, 1, nan_is_error=True)
    add_rule(ws, rng("J"), f'AND({has},OR({blank(R("J"))},LEFT({R("AA")},1)="#",{R("AB")}="#LISTE"))', DXF_ERR)
    lookup_rules(ws, rng("K"), "AA", "AE", 1, True)
    lookup_rules(ws, rng("L"), "AB", "AF", 2, False)
    lookup_rules(ws, rng("O"), "AC", "AG", 3, True)
    add_rule(ws, rng("N"), f'LEFT({R("AC")},1)="#"', DXF_ERR, stop=True)
    add_rule(ws, rng("N"), f'AND({has},{blank(R("N"))})', DXF_HIN)
    add_rule(ws, rng("M"), f'LEN({R("M")})>254', DXF_ERR)
    a, first = R("A"), "INDEX($A:$A,2)"
    add_rule(ws, rng("A"), f'AND({has},OR({blank(a)},AND(NOT({blank(first)}),TRIM({a}&"")<>TRIM({first}&""))))', DXF_HIN)
    carry_rules(ws, rng("P"), "P", "AnspracheVon")
    carry_rules(ws, rng("Q"), "Q", "Datum", is_date=True)
    check_column_rules(ws, rng("T"), "T", "T1", last, missing)


def build_einzelfund(ws):
    last = EF_LAST
    styles = common_styles(ws, 2, last, 17)
    for row in ws.iter_rows(min_row=2, max_row=max(ws.max_row, last + 1)):
        for cell in row:
            cell.value = None
    reset_rows(ws, 2, max(ws.max_row, last + 1))
    for r in range(2, last + 1):
        for c, st in styles.items():
            ws.cell(r, c)._style = copy.copy(st)
        for col, f in ef_formulas(r).items():
            ws[f"{col}{r}"].value = f
        for col in ("Q",) + tuple(h for h, _ in HELPERS):
            body_style(ws[f"{col}{r}"])
    ws[f"A{last + 1}"].value = (f'=IF(B{last}<>"","Die maximal zulässige Listenlänge von 500 Zeilen ist hier erreicht, '
                                f'für weitere Funde ist eine neue Liste anzulegen!","")')
    ws[f"A{last + 1}"].font = Font(name=FONT, size=9, bold=True, color="C00000")
    missing = missing_formula_count(("B", "H", "L"), "AD")
    ws["P1"].value = f'=IF((SUM(P2:P{last}))>0,"Kommentar zu lang!","-")'
    header_cell(ws, "Q1", header_count_formula("Q", last, missing))
    set_col_width(ws, "Q", 75)
    set_col_width(ws, "O", 11)
    set_col_width(ws, "L", 8.5)
    for col, text in HELPERS:
        header_cell(ws, f"{col}1", text.replace("(K/L/O)", "(I/J/M)"))
        set_col_width(ws, col, 22, hidden=True)

    ws.data_validations.dataValidation = []
    rng = lambda c: f"{c}2:{c}{last}"
    add_dv(ws, rng("H"), allow_blank=False, type="list", formula1="Liste_ObjKuerzel", errorStyle="warning",
           promptTitle="ObjKuerzel", prompt="Objektkürzel aus der ObjKuerzelliste. Material und Ansprache "
                                             "werden automatisch ergänzt.",
           errorTitle="Unbekanntes Kürzel", error="Dieses Kürzel steht nicht in der ObjKuerzelliste. Trotzdem übernehmen?")
    dvl = add_dv(ws, rng("L"), allow_blank=False, type="list", formula1="Liste_Datkode", errorStyle="warning",
                 promptTitle="Datkode", prompt="Zahl aus der Datierung_Begriffsliste.",
                 errorTitle="Unbekannter Datkode",
                 error="Dieser Datkode steht nicht in der Datierung_Begriffsliste. Trotzdem übernehmen?")
    dvl.showDropDown = True
    for col, name in (("B", "Stellennr."), ("C", "Punktnr.")):
        add_dv(ws, rng(col), type="whole", operator="greaterThanOrEqual", formula1="0", errorStyle="warning",
               promptTitle=name, prompt=f"{name} (ganze Zahl).", errorTitle=name,
               error=f"{name} sollte eine ganze Zahl ab 0 sein. Trotzdem übernehmen?")
    for col, name in (("D", "Rechts"), ("E", "Hoch"), ("F", "Hoehe"), ("G", "Gewicht")):
        add_dv(ws, rng(col), type="decimal", operator="greaterThanOrEqual", formula1="0", errorStyle="warning",
               promptTitle=name, prompt=f"{name} als Zahl (Dezimalkomma).", errorTitle=name,
               error=f"{name} sollte eine Zahl sein. Trotzdem übernehmen?")
    add_dv(ws, rng("K"), type="textLength", operator="lessThanOrEqual", formula1="254", errorStyle="warning",
           promptTitle="Kommentar", prompt="Höchstens 254 Zeichen.", errorTitle="Kommentar zu lang",
           error="Der Kommentar ist länger als 254 Zeichen. Trotzdem übernehmen?")
    add_dv(ws, rng("O"), type="date", operator="between", formula1=DMIN, formula2=DMAX, errorStyle="warning",
           promptTitle="Datum", prompt="Datum der Ansprache. Wird nach unten übernommen.",
           errorTitle="Datum", error="Das ist kein gültiges Datum (ab 1990). Trotzdem übernehmen?")
    for col, helper, what, src in (("I", "AA", "Das Material", "Kürzel"), ("J", "AB", "Die Ansprache", "Kürzel"),
                                   ("M", "AC", "Die Datierung", "Datkode")):
        add_dv(ws, rng(col), type="custom", formula1=f'OR({R(helper)}="",LEFT({R(helper)},1)="#")',
               errorStyle="warning", promptTitle="Wird automatisch ausgefüllt",
               prompt=f"{what} wird aus dem {src} ermittelt (Formel). Bitte nicht überschreiben.",
               errorTitle="Automatische Spalte",
               error=f"{what} wird automatisch aus dem {src} ermittelt. Trotzdem von Hand überschreiben?")

    has = f'{R("AD")}=TRUE'
    add_rule(ws, f"A2:Q{last}", f'AND(LEN({R("B")}&{R("H")}&{R("L")})>0,OR({R("AD")}="",'
                                 f'IFERROR(NOT(_xlfn.ISFORMULA({R("Q")})),FALSE)))', DXF_ERR, stop=True)
    number_rules(ws, rng("B"), "B", has, 0)
    number_rules(ws, rng("C"), "C", has, 0)
    for col in "DEF":
        add_rule(ws, rng(col), f"AND({has},NOT(ISNUMBER({R(col)})))", DXF_HIN)
    number_rules(ws, rng("G"), "G", has, None, required=False)
    add_rule(ws, rng("H"), f'AND({has},OR({blank(R("H"))},LEFT({R("AA")},1)="#",{R("AB")}="#LISTE"))', DXF_ERR)
    lookup_rules(ws, rng("I"), "AA", "AE", 1, True)
    lookup_rules(ws, rng("J"), "AB", "AF", 2, False)
    lookup_rules(ws, rng("M"), "AC", "AG", 3, True)
    add_rule(ws, rng("L"), f'LEFT({R("AC")},1)="#"', DXF_ERR, stop=True)
    add_rule(ws, rng("L"), f'AND({has},{blank(R("L"))})', DXF_HIN)
    add_rule(ws, rng("K"), f'LEN({R("K")})>254', DXF_ERR)
    a, first = R("A"), "INDEX($A:$A,2)"
    add_rule(ws, rng("A"), f"ISERROR({a})", DXF_ERR, stop=True)
    add_rule(ws, rng("A"), f'AND({has},OR({blank(a)},AND(NOT({blank(first)}),TRIM({a}&"")<>TRIM({first}&""))))', DXF_HIN)
    carry_rules(ws, rng("N"), "N", "AnspracheVon")
    carry_rules(ws, rng("O"), "O", "Datum", is_date=True)
    check_column_rules(ws, rng("Q"), "Q", "Q1", last, missing)


def fix_known_list_errors(ws, notes):
    """Offensichtliche Tippfehler in der ObjKuerzelliste beheben (wird gemeldet).

    „fwbs → Randscherbe“: bei allen anderen Waren heißt die Randscherbe *rs, „fwrs“ fehlt,
    „fwbs“ steht doppelt (Rand- und Bodenscherbe). Die Formeln nehmen den ersten Eintrag –
    „fwbs“ lieferte also fälschlich „Randscherbe“."""
    keys = [str(ws.cell(r, 1).value).strip() for r in range(2, OK_LAST + 1) if ws.cell(r, 1).value]
    if "fwrs" in keys:
        return
    for r in range(2, OK_LAST + 1):
        if str(ws.cell(r, 1).value).strip() == "fwbs" and str(ws.cell(r, 4).value).strip() == "wk010702":
            ws.cell(r, 1).value = "fwrs"
            notes.append(f"ObjKuerzelliste Zeile {r}: „fwbs“ (Randscherbe) in „fwrs“ umbenannt – „fwbs“ stand "
                         f"doppelt und lieferte deshalb „Randscherbe“ statt „Bodenscherbe“.")
            return


def build_objkuerzel(ws):
    last = OK_LAST
    styles = common_styles(ws, 2, 282, 5)
    for r in range(2, last + 1):
        if r > 351:
            for c in (3, 5):
                ws.cell(r, c)._style = copy.copy(styles[c])
        for col, f in ok_formulas(r).items():
            ws[f"{col}{r}"].value = f
        body_style(ws[f"F{r}"])
    missing = f"SUMPRODUCT((LEN(B2:B{COUNT_TO // 10})>0)*ISBLANK(C2:C{COUNT_TO // 10}))"
    header_cell(ws, "F1", header_count_formula("F", last, missing))
    set_col_width(ws, "F", 70)
    rng = lambda c: f"{c}2:{c}{last}"
    a, b, c, d = R("A"), R("B"), R("C"), R("D")
    keys = f"$A$2:$A${last}"
    same = (f'COUNTIFS({keys},{a},$B$2:$B${last},{b}&"",$D$2:$D${last},{d}&"")=COUNTIF({keys},{a})')
    wild = f'OR(ISNUMBER(FIND("*",{a})),ISNUMBER(FIND("?",{a})),ISNUMBER(FIND("~",{a})))'
    add_rule(ws, rng("A"), f'AND(({a}&{b}&{d})<>"",OR({blank(a)},{a}&""<>TRIM({a}&""),{wild},'
                           f'AND(COUNTIF({keys},{a})>1,NOT({same})),AND(NOT({blank(b)}),ISBLANK({c}))))',
             DXF_ERR, stop=True)
    add_rule(ws, rng("A"), f'AND(NOT({blank(a)}),COUNTIF({keys},{a})>1)', DXF_HIN)
    add_rule(ws, rng("C"), f'ISERROR({R("C")})', DXF_ERR)
    add_rule(ws, rng("E"), f'ISERROR({R("E")})', DXF_ERR)
    check_column_rules(ws, rng("F"), "F", "F1", last, missing)


def build_anleitung(wb, notes):
    ws = wb.create_sheet("Anleitung", 0)
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 32
    ws.column_dimensions["C"].width = 100
    title = Font(name=FONT, size=14, bold=True, color="263238")
    h2 = Font(name=FONT, size=11, bold=True, color="263238")
    norm, bold = Font(name=FONT, size=9), Font(name=FONT, size=9, bold=True)
    wrap = Alignment(wrap_text=True, vertical="top")
    thin = Side(style="thin", color="BFBFBF")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    state = {"r": 4}

    def line(b="", c="", fb=norm, fc=norm, fill=None, height=None):
        r = state["r"]
        ws[f"B{r}"].value, ws[f"C{r}"].value = b, c
        ws[f"B{r}"].font, ws[f"C{r}"].font = fb, fc
        ws[f"B{r}"].alignment = ws[f"C{r}"].alignment = wrap
        if fill:
            ws[f"B{r}"].fill = PatternFill("solid", start_color=fill, end_color=fill)
            ws[f"B{r}"].border = box
        if height:
            ws.row_dimensions[r].height = height
        state["r"] += 1

    def gap():
        state["r"] += 1

    ws["B2"].value = "Fundliste – Vorlage mit automatischer Prüfung"
    ws["B2"].font = title
    line("So wird die Liste ausgefüllt", fb=h2)
    line("Fundliste / Einzelfunddaten",
         "Pro Fund eine Zeile ausfüllen. Neue Funde am besten unten anschließen (8000 Zeilen sind vorbereitet) "
         "und bei Bedarf danach sortieren.", height=24)
    line("Neue Zeile mitten in der Liste",
         "Eine vorhandene Zeile am Zeilenkopf markieren → Kopieren → Rechtsklick auf die Zielzeile → „Kopierte "
         "Zellen einfügen“, dann die Einträge überschreiben. So werden die Formeln mitkopiert. Eine leer "
         "eingefügte Zeile hat keine Formeln und wird rot markiert.", height=36)
    line("Weiß (Aktivität, Stelle, Position, Anzahl, Kommentar)", "Von Hand eintragen.", height=24)
    line("Orange (ObjKuerzl)", "Objektkürzel eintragen oder aus der Auswahlliste wählen.", fill="F9CB9C")
    line("Grün (Datkode)", "Datierungscode (Zahl) aus der Datierung_Begriffsliste eintragen.", fill="D9EAD3")
    line("Grau (Material, Ansprache, Datierung)",
         "Wird automatisch aus Kürzel bzw. Datkode ermittelt – bitte nicht überschreiben. Ausnahme: Das Kürzel "
         "liefert keinen Wert, oder eine genauere Ansprache ist nötig.", fill="D8D8D8", height=36)
    line("AnspracheVon / Datum",
         "In die erste Zeile eintragen – der Wert wird nach unten übernommen (solange die Stellennr. ausgefüllt "
         "ist), bis ein neuer eingetragen wird. Vor dem Sortieren diese beiden Spalten kopieren und als Werte "
         "einfügen, sonst werden die Namen/Daten neu verteilt.", height=48)
    line("Status-Legende (Spalte U)",
         "Die farbige Legende des Teams (z. B. „mit Doku abgeglichen“) bleibt wie bisher nutzbar. Die "
         "Prüffarben unten sind bewusst anders gewählt.", height=24)
    gap()
    line("Automatische Prüfung", fb=h2)
    line("Spalte „Prüfung“",
         "Zeigt für jede Zeile, was nicht stimmt – mit Begründung. Die Kopfzeile zählt alle Zeilen mit Fehlern "
         "und Hinweisen der ganzen Liste (rot = Fehler vorhanden, grün = alles in Ordnung). "
         "Fundliste: Spalte T, Einzelfunddaten: Spalte Q, ObjKuerzelliste: Spalte F.", height=48)
    line("FEHLER", "Muss korrigiert werden (z. B. Kürzel unbekannt, Material passt nicht zum Kürzel, Anzahl fehlt). "
                   "Zelle und Prüftext werden hellrot markiert.", fill=F_ERR_FILL,
         fb=Font(name=FONT, size=9, bold=True, color=F_ERR_FONT), height=24)
    line("HINWEIS", "Bitte prüfen, kann aber Absicht sein (z. B. genauere Ansprache von Hand, Datkode fehlt, "
                    "abweichende Aktivitätsnummer). Pfirsichfarben markiert.", fill=F_HIN_FILL,
         fb=Font(name=FONT, size=9, bold=True, color=F_HIN_FONT), height=24)
    line("Ganze Zeile rot",
         "In der Zeile stehen Daten, aber keine Prüfformeln (z. B. leer eingefügte Zeile oder Werte über die "
         "Formeln kopiert). Formeln aus einer Nachbarzeile kopieren.", height=24)
    line("Beim Eintippen",
         "Ungültige Eingaben (unbekanntes Kürzel/Datkode, Anzahl keine ganze Zahl, Kommentar über 254 Zeichen, "
         "Datum ungültig, Überschreiben einer automatischen Spalte …) lösen eine Warnmeldung aus. Mit „Ja“ wird "
         "der Wert trotzdem übernommen und markiert. Eingefügte Werte (Strg+V) werden nicht gewarnt, aber geprüft.",
         height=48)
    line("Unempfindlich gegen Verrutschen",
         "Material, Ansprache, Datierung und die Prüfung lesen immer das Kürzel/den Datkode der eigenen Zeile. "
         "Auch wenn Zellen eingefügt oder gelöscht werden, kann nichts mehr unbemerkt verrutschen.", height=24)
    gap()
    line("Was geprüft wird", fb=h2)
    checks = [
        ("Stellennr. / Positionsnr.", "fehlen (FEHLER) oder sind keine ganze Zahl ab 0 (HINWEIS)"),
        ("Anzahl", "fehlt oder ist keine ganze Zahl ab 1 (FEHLER)"),
        ("ObjKuerzl", "fehlt, steht nicht in der ObjKuerzelliste (auch bei Leerzeichen), enthält ? oder *, oder der "
                      "Listeneintrag selbst ist fehlerhaft (FEHLER)"),
        ("Material", "passt nicht zum Kürzel, ist gelöscht, oder die Formel verweist auf eine andere Zeile (FEHLER); "
                     "von Hand statt per Formel eingetragen (HINWEIS)"),
        ("Ansprache", "Formel verweist auf eine andere Zeile oder ist gelöscht (FEHLER); von Hand abweichend "
                      "eingetragen (HINWEIS)"),
        ("Datkode", "fehlt (HINWEIS) oder steht nicht in der Datierung_Begriffsliste bzw. wurde als Text "
                    "eingegeben (FEHLER)"),
        ("Datierung", "passt nicht zum Datkode, ist gelöscht oder verweist auf eine andere Zeile (FEHLER); von Hand "
                      "statt per Formel (HINWEIS)"),
        ("Kommentar", "länger als 254 Zeichen (FEHLER)"),
        ("AnspracheVon / Datum", "zeigt einen Fehlerwert oder die Spaltenüberschrift (FEHLER); fehlt oder Datum "
                                 "ungültig (HINWEIS) – gemeldet in der Zeile, in der es beginnt"),
        ("Aktivität", "fehlt, ist anders geschrieben oder hat eine andere Nummer als Zeile 2, z. B. durch "
                      "Herunterziehen hochgezählt (HINWEIS)"),
        ("Einzelfunddaten zusätzlich", "Koordinaten fehlen oder sind keine Zahl, Gewicht keine Zahl (HINWEIS)"),
        ("ObjKuerzelliste", "Kürzel fehlt/mit Leerzeichen/mit ? oder *, doppelt mit unterschiedlichem Inhalt "
                            "(FEHLER) bzw. gleichem Inhalt (HINWEIS), MatNummer/AnsNummer unbekannt, Formel in "
                            "Spalte C/E fehlt (FEHLER)"),
    ]
    for b, c in checks:
        line(b, c, fb=bold, height=24 if len(c) > 100 else None)
    gap()
    line("Beispielzeile (Fundliste)", fb=h2)
    heads = ["Aktivitaet", "Stellennr.", "Positionsnr.", "Anzahl", "ObjKuerzl", "Material", "Probe (Objekttyp)",
             "Kommentar", "Datkode", "Datierung"]
    vals = ["OV_2099_0001", 370, 45, 1, "iwws", "Irdenware (Material)", "Wandscherbe", "rote IW, innen glasiert",
            130501, "Hochmittelalter"]
    line("Spalten A–C, H, J–O:", " | ".join(heads), fb=bold, fc=bold)
    line("", " | ".join(str(v) for v in vals))
    line("", "Material, Ansprache und Datierung ergänzt die Liste selbst – eingetragen werden nur Kürzel und Datkode.",
         fc=Font(name=FONT, size=9, italic=True, color="5F6368"))
    gap()
    line("Übersicht (live)", fb=h2)
    over = [
        ("Fundliste: Einträge", f"=COUNTIF(Fundliste!AD2:AD{FUND_LAST},TRUE)"),
        ("Fundliste: Gesamtanzahl Funde", f"=SUM(Fundliste!H2:H{FUND_LAST})"),
        ("Fundliste: Zeilen mit Fehlern", f'=COUNTIF(Fundliste!T2:T{FUND_LAST},"*FEHLER:*")'),
        ("Fundliste: Zeilen mit Hinweisen", f'=COUNTIF(Fundliste!T2:T{FUND_LAST},"*HINWEIS:*")'),
        ("Einzelfunddaten: Einträge", f"=COUNTIF(Einzelfunddaten!AD2:AD{EF_LAST},TRUE)"),
        ("Einzelfunddaten: Zeilen mit Fehlern", f'=COUNTIF(Einzelfunddaten!Q2:Q{EF_LAST},"*FEHLER:*")'),
        ("ObjKuerzelliste: Zeilen mit Fehlern", f'=COUNTIF(ObjKuerzelliste!F2:F{OK_LAST},"*FEHLER:*")'),
    ]
    for b, f in over:
        r = state["r"]
        ws[f"B{r}"].value, ws[f"C{r}"].value = b, f
        ws[f"B{r}"].font, ws[f"C{r}"].font = bold, norm
        ws[f"C{r}"].alignment = Alignment(horizontal="left")
        if "Fehlern" in b:
            add_rule(ws, f"C{r}", f"$C{r}>0", DXF_ERR)
        state["r"] += 1
    gap()
    line("Tipps", fb=h2)
    line("Neue Kürzel", "Am Ende der ObjKuerzelliste eintragen (Formeln sind bis Zeile 1000 vorbereitet). Fehler in "
                        "der Liste zeigt dort Spalte F.", height=24)
    line("Excel 2010", "Dort fehlt die Funktion ISTFORMEL: Meldungen „von Hand eingetragen“ entfallen, Abweichungen "
                       "werden neutral gemeldet. Alles andere funktioniert.", height=24)
    line("Reparatur", "Ist eine alte Liste schon durcheinander (verrutschte Spalten, kaputte Formeln), hilft das "
                      "Programm „Fundlisten-Reparatur“.")
    for n in notes:
        line("Geändert gegenüber dem Original", n, height=24)
    gap()
    line("Haftungsausschluss", fb=h2)
    line("", "Die automatische Prüfung ist eine Hilfe und kann irren oder Fehler übersehen. Ohne jede "
             "Gewährleistung; Nutzung auf eigene Verantwortung. Keine Haftung für Schäden, Datenverluste oder "
             "Fehlinterpretationen, soweit gesetzlich zulässig. Erstellt mit „Fundlisten-Reparatur“ "
             "(GPL-3.0-or-later).", height=36)
    ws.sheet_properties.tabColor = "1A73E8"
    return ws


# --------------------------------------------------------------------------- Ablauf
def excel_recalc(path_in, path_out):
    """Mit Excel öffnen, vollständig berechnen und speichern (falls Excel vorhanden)."""
    ps = f"""
$ErrorActionPreference = 'Stop'
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false
try {{
  $wb = $xl.Workbooks.Open('{path_in}')
  $xl.CalculateFull()
  $wb.Worksheets.Item('Fundliste').Activate()
  $wb.SaveAs('{path_out}', 51)
  $wb.Close($false)
}} finally {{ $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl) }}
"""
    r = subprocess.run(["powershell", "-NoProfile", "-Command", ps], capture_output=True, text=True)
    return r.returncode == 0, (r.stdout + r.stderr).strip()


def build(src, dst, use_excel=True, progress=print):
    progress("Lese Vorlage …")
    wb = load_workbook(src)
    for name, ref in (("Liste_ObjKuerzel", OKKEYS), ("Liste_Datkode", DATKEYS)):
        if name in wb.defined_names:
            del wb.defined_names[name]
        wb.defined_names[name] = DefinedName(name, attr_text=ref)
    notes = []
    fix_known_list_errors(wb["ObjKuerzelliste"], notes)
    for n in notes:
        progress("Korrektur: " + n)
    progress("Fundliste …")
    build_fundliste(wb["Fundliste"])
    progress("Einzelfunddaten …")
    build_einzelfund(wb["Einzelfunddaten"])
    progress("ObjKuerzelliste …")
    build_objkuerzel(wb["ObjKuerzelliste"])
    build_anleitung(wb, notes)
    # Formellängen prüfen (Excel-Grenze 8192 Zeichen)
    longest = max(len(str(c.value)) for ws in wb.worksheets for row in ws.iter_rows(max_row=3)
                  for c in row if isinstance(c.value, str) and c.value.startswith("="))
    progress(f"Längste Formel: {longest} Zeichen")
    if longest > 8000:
        raise ValueError(f"Formel zu lang ({longest} Zeichen)")
    wb.active = wb.sheetnames.index("Fundliste")
    for ws in wb.worksheets:
        ws.sheet_view.tabSelected = ws.title == "Fundliste"
    wb.calculation.fullCalcOnLoad = True
    tmp = os.path.join(tempfile.gettempdir(), "fl_vorlage_roh.xlsx")
    progress("Speichere …")
    wb.save(tmp)
    if use_excel:
        progress("Berechne mit Excel …")
        ok, out = excel_recalc(os.path.abspath(tmp), os.path.abspath(dst))
        if ok:
            os.remove(tmp)
            return dst
        progress("Excel nicht verfügbar – die Datei wird beim ersten Öffnen berechnet. (" + out[:200] + ")")
    os.replace(tmp, dst)
    return dst


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print(__doc__)
        raise SystemExit(2)
    print(build(sys.argv[1], sys.argv[2]))
