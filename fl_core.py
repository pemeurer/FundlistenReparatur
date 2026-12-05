# -*- coding: utf-8 -*-
# SPDX-License-Identifier: GPL-3.0-or-later
"""Analyse und Reparatur von Fundlisten (Excel, .xlsx).

Erkennt typische Schäden in Fundlisten-Vorlagen (Fundliste / Einzelfunddaten mit
ObjKuerzelliste und Begriffslisten):

* verrutschte Spalten (Zellen eingefügt/gelöscht -> Material, Ansprache … gehören
  zur Nachbarzeile), inklusive der von Hand eingetragenen Werte
* Formeln, die auf eine falsche Zeile verweisen
* fehlende oder durch feste Werte ersetzte Formeln
* Summenzeilen, die nicht alle Zeilen erfassen
* versehentlich in Datenspalten kopierte Formeln
* zu kleine Nachschlagebereiche (SVERWEIS/VLOOKUP)
* defekte Übertragsformeln (z. B. "AnspracheVon", "Datum")

Handeinträge (z. B. eine von Hand geschriebene Ansprache, wenn das Kürzel keine
liefert) bleiben erhalten. Abweichungen zwischen Handeintrag und Kürzel werden
zur Entscheidung vorgelegt.
"""
from __future__ import annotations

import collections
import csv
import datetime
import os
import re
import zipfile
from dataclasses import dataclass, field

from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter

import fl_formula as F

HEADER_ROW = 1
FIRST_ROW = 2

# Kategorie -> (Überschrift, Standard: anwenden?, Art)
CATEGORIES = collections.OrderedDict([
    ("verschiebung", ("Spalte verrutscht – Inhalt gehört in eine andere Zeile", True, "fix")),
    ("bezug", ("Formel verweist auf eine falsche Zeile", True, "fix")),
    ("fehlend", ("Formel fehlt", True, "fix")),
    ("wert_gleich", ("Fester Wert statt Formel (Wert bleibt gleich)", True, "fix")),
    ("leerwert", ("Leerzeichen statt Formel", True, "fix")),
    ("summe", ("Summenzeile erfasst nicht alle Zeilen", True, "fix")),
    ("fremdformel", ("Versehentlich kopierte Formel in Datenspalte", True, "fix")),
    ("bereich", ("Nachschlagebereich zu klein", True, "fix")),
    ("warnung", ("Rote Warnmarkierung bei Unstimmigkeiten in die Liste einbauen", True, "feature")),
    ("konflikt", ("Handeintrag passt nicht zu Kürzel/Code – bitte entscheiden", False, "decide")),
    ("uebertrag", ("Übertragsformel (Wert aus Zeile darüber) defekt – optional", False, "optional")),
    ("aktivitaet", ("Abweichende Aktivitätsnummer – optional vereinheitlichen", False, "optional")),
    ("unbekannt", ("Kürzel/Code nicht in der Liste (nur Hinweis)", False, "info")),
])


# =========================================================================== Mappe
class Book:
    """Zelleninhalte einer Arbeitsmappe (Formeln, Konstanten, gespeicherte Ergebnisse)."""

    def __init__(self):
        self.path = None
        self.order = []
        self.cells = {}    # blatt -> {(r, c): ("f", text) | ("v", wert)}
        self.cached = {}   # blatt -> {(r, c): wert}
        self.dims = {}     # blatt -> (max_row, max_col)

    @classmethod
    def load(cls, path, progress=None):
        b = cls()
        b.path = path
        say = progress or (lambda *a: None)
        say("Lese Formeln …")
        wb = load_workbook(path, read_only=True)
        try:
            for ws in wb.worksheets:
                cells = {}
                mr = mc = 0
                for row in ws.iter_rows():
                    for cell in row:
                        v = cell.value
                        if v is None:
                            continue
                        r, c = cell.row, cell.column
                        txt = getattr(v, "text", None)  # ArrayFormula
                        if txt is not None:
                            v = txt
                        if isinstance(v, str) and v.startswith("=") and len(v) > 1:
                            cells[(r, c)] = ("f", v[1:])
                        else:
                            cells[(r, c)] = ("v", v)
                        mr, mc = max(mr, r), max(mc, c)
                b.order.append(ws.title)
                b.cells[ws.title] = cells
                b.dims[ws.title] = (mr, mc)
        finally:
            wb.close()
        say("Lese gespeicherte Ergebnisse …")
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            for ws in wb.worksheets:
                cells = b.cells[ws.title]
                cache = {}
                for row in ws.iter_rows():
                    for cell in row:
                        if cell.value is None:
                            continue
                        k = (cell.row, cell.column)
                        if k in cells and cells[k][0] == "f":
                            cache[k] = cell.value
                b.cached[ws.title] = cache
        finally:
            wb.close()
        return b

    # Schnittstelle für den Auswerter
    def has_sheet(self, name):
        return name in self.cells

    def get(self, sheet, r, c):
        d = self.cells.get(sheet)
        return d.get((r, c)) if d is not None else None

    def shown(self, sheet, r, c):
        raw = self.get(sheet, r, c)
        if raw is None:
            return None
        if raw[0] == "f":
            return self.cached.get(sheet, {}).get((r, c))
        return raw[1]

    def header(self, sheet, c):
        v = self.shown(sheet, HEADER_ROW, c)
        return F.display(v) if v is not None else get_column_letter(c)


class Overlay:
    """Mappe mit geplanten Änderungen (für die Neuberechnung)."""

    def __init__(self, book, raw_edits):
        self.book = book
        self.edits = raw_edits  # (blatt, r, c) -> ("f", t) | ("v", w) | None

    def has_sheet(self, name):
        return self.book.has_sheet(name)

    def get(self, sheet, r, c):
        k = (sheet, r, c)
        if k in self.edits:
            return self.edits[k]
        return self.book.get(sheet, r, c)


# =========================================================================== Ergebnisobjekte
@dataclass
class NewContent:
    kind: str                 # "formula" | "value" | "empty"
    formula: str = None       # ohne "="
    value: object = None
    src: tuple = None         # (blatt, r, c): verschobener Inhalt – Original-XML übernehmen

    def raw(self):
        if self.kind == "formula":
            return ("f", self.formula)
        if self.kind == "value":
            return ("v", self.value)
        return None


@dataclass
class Option:
    label: str
    edits: dict               # (blatt, r, c) -> NewContent
    preview: str = ""
    transform: tuple = None   # (regex, ersatz) für Formeltext in allen Formeln
    features: list = None     # bedingte Formatierungen: [{"sheet", "sqref", "formula"}]


@dataclass
class Item:
    id: int
    cat: str
    sheet: str
    row: int
    cols: list
    summary: str
    detail: str
    old_text: str
    options: list
    selected: int = 0
    apply: bool = True
    context: dict = field(default_factory=dict)

    @property
    def new_text(self):
        if not self.options:
            return ""
        return self.options[self.selected].preview

    @property
    def cell_ref(self):
        if not self.cols:
            return ""
        return ", ".join(f"{get_column_letter(c)}{self.row}" for c in self.cols)


@dataclass
class ColInfo:
    sheet: str
    col: int
    header: str
    kind: str                 # "row" | "carry"
    dom: tuple
    dom_items: tuple
    canon: tuple
    inputs: list
    primary: int
    count: int
    exemplar: tuple           # (zeile, formel)


@dataclass
class Analysis:
    book: Book
    items: list
    colinfos: list
    notes: list
    stats: dict

    def by_category(self):
        out = collections.OrderedDict((k, []) for k in CATEGORIES)
        for it in self.items:
            out.setdefault(it.cat, []).append(it)
        return out


# =========================================================================== Hilfen
def _letters(c):
    return get_column_letter(c)


def _norm_text(v):
    return F.display(v).strip()


def _describe_raw(book, sheet, r, c, raw=None, cached=None):
    """Lesbare Beschreibung eines Zelleninhalts: 'Wert' oder 'Wert  [ƒ→J12]'."""
    if raw is None:
        raw = book.get(sheet, r, c)
    if raw is None:
        return "(leer)"
    if raw[0] == "v":
        s = F.display(raw[1])
        return f"„{s}“ (fest)" if s.strip() else "(nur Leerzeichen)"
    if cached is None:
        cached = book.cached.get(sheet, {}).get((r, c))
    refs = F.ref_rows(raw[1], r, c)
    tgt = ""
    if refs:
        col, dr = refs[0]
        tgt = f"{_letters(col)}{r + dr}"
    val = F.display(cached)
    return f"{val or '(leer)'}  [Formel→{tgt}]" if tgt else f"{val or '(leer)'}  [Formel]"


_STEM = re.compile(r"[a-zäöüß]{4,}")
_STOP = {"material", "metall", "ware", "ohne", "kommentar", "probe", "objekttyp", "scherbe"}


def _stems(text):
    return {w[:5] for w in _STEM.findall(str(text).casefold()) if w not in _STOP}


# =========================================================================== Analyse
class Analyzer:
    def __init__(self, book, progress=None):
        self.book = book
        self.say = progress or (lambda *a: None)
        self.ev = F.Evaluator(book)
        self.items = []
        self.notes = []
        self.colinfos = []
        self._id = 0
        self._row_text_cache = {}

    # ------------------------------------------------------------------ Hilfen
    def _new_item(self, **kw):
        self._id += 1
        cat = kw["cat"]
        kw.setdefault("apply", CATEGORIES[cat][1])
        it = Item(id=self._id, **kw)
        self.items.append(it)
        return it

    def context(self, sheet, r):
        """Kurzinfo zur Zeile (Stelle/Position/Kürzel …) für die Anzeige."""
        info = collections.OrderedDict()
        mr, mc = self.book.dims[sheet]
        for c in range(1, min(mc, 30) + 1):
            h = self.book.header(sheet, c)
            hl = h.casefold()
            if any(k in hl for k in ("stelle", "position", "punkt")):
                info[h] = F.display(self.book.shown(sheet, r, c))
        return info

    def row_text(self, sheet, r, skip_col):
        key = (sheet, r, skip_col)
        if key not in self._row_text_cache:
            parts = []
            mr, mc = self.book.dims[sheet]
            for c in range(1, mc + 1):
                if c == skip_col:
                    continue
                v = self.book.shown(sheet, r, c)
                if isinstance(v, str):
                    parts.append(v)
            self._row_text_cache[key] = " ".join(parts).casefold()
        return self._row_text_cache[key]

    # ------------------------------------------------------------------ Spalten erkennen
    def detect_columns(self, sheet):
        mr, mc = self.book.dims[sheet]
        bycol = collections.defaultdict(list)
        for (r, c), raw in self.book.cells[sheet].items():
            if raw[0] == "f" and r >= FIRST_ROW:
                bycol[c].append((r, raw[1]))
        infos = []
        for c, flist in sorted(bycol.items()):
            groups = collections.Counter()
            examples = {}
            parsed = []
            for r, f in flist:
                try:
                    items, _ = F.template(f, r, c)
                except Exception:
                    continue
                s = F.structure(items)
                parsed.append((r, f, items, s))
                if ("E",) in s:
                    continue
                groups[s] += 1
                examples.setdefault(s, (r, f, items))
            if not groups:
                continue
            dom, cnt = groups.most_common(1)[0]
            if cnt < 3:
                continue
            ex_r, ex_f, ex_items = examples[dom]
            has_rel = any(it[0] == "R" and it[2] is None and not it[1][2] for it in ex_items)
            if not has_rel:
                continue
            canon = F.canonical_items(ex_items, c)
            kind = "carry" if any(
                it[0] == "R" and it[2] is None and not it[1][2] and F.own_column(it[1], c) for it in ex_items
            ) else "row"
            inputs = []
            for it in ex_items:
                if it[0] == "R" and it[2] is None and not it[1][2] and not F.own_column(it[1], c):
                    rc = F.referenced_column(it[1], c)
                    if rc not in inputs:
                        inputs.append(rc)
            if not inputs and kind == "row":
                continue
            # Beispiel möglichst in kanonischer Form
            for r, f, items, s in parsed:
                if s == dom and tuple(_canon_cmp(items)) == tuple(_canon_cmp(canon)):
                    ex_r, ex_f, ex_items = r, f, items
                    break
            infos.append(ColInfo(
                sheet=sheet, col=c, header=self.book.header(sheet, c), kind=kind, dom=dom,
                dom_items=ex_items, canon=canon, inputs=inputs, primary=inputs[0] if inputs else c,
                count=cnt, exemplar=(ex_r, ex_f),
            ))
        return infos

    def canon_formula(self, ci, row, own=None):
        """Kanonische Formel der Spalte für eine Zeile."""
        if own is not None:
            try:
                items, _ = F.template(own, row, ci.col)
                if F.structure_matches(F.structure(items), ci.dom):
                    return F.render_with_items(own, row, ci.col, ci.canon)
            except Exception:
                pass
        return F.render_with_items(ci.exemplar[1], row, ci.col, ci.canon)

    def expected(self, ci, row):
        return self.ev.formula(self.canon_formula(ci, row), ci.sheet, row, ci.col)

    # ------------------------------------------------------------------ Hauptablauf
    def run(self):
        book = self.book
        data_infos = []
        for sheet in book.order:
            infos = self.detect_columns(sheet)
            self.colinfos.extend(infos)
            data_infos.extend(infos)
        for ci in data_infos:
            if ci.kind == "row":
                self.say(f"Prüfe {ci.sheet} · Spalte {_letters(ci.col)} ({ci.header}) …")
                self.analyze_row_column(ci)
        self.build_row_items()
        for ci in data_infos:
            if ci.kind == "carry":
                self.analyze_carry_column(ci)
        self.say("Prüfe Summenzeilen, Fremdformeln, Nachschlagebereiche …")
        for sheet in book.order:
            self.check_sums(sheet)
            self.check_foreign(sheet, [ci for ci in data_infos if ci.sheet == sheet])
        self.check_ranges(data_infos)
        self.check_lists()
        self.check_warnings(data_infos)
        for sheet in sorted({ci.sheet for ci in data_infos}, key=book.order.index):
            self.check_activity(sheet)
        stats = collections.Counter(it.cat for it in self.items)
        return Analysis(book=book, items=self.items, colinfos=self.colinfos, notes=self.notes, stats=dict(stats))

    # ------------------------------------------------------------------ verrutschte Spalten
    def _deltas(self, ci):
        """(zeile, delta) aller Formeln der Spalte, die zur dominanten Struktur passen."""
        out = []
        cells = self.book.cells[ci.sheet]
        for (r, c), raw in cells.items():
            if c != ci.col or raw[0] != "f" or r < FIRST_ROW:
                continue
            try:
                items, _ = F.template(raw[1], r, c)
            except Exception:
                continue
            if not F.structure_matches(F.structure(items), ci.dom):
                continue
            d = None
            for it in items:
                if it[0] == "R" and it[2] is None and not it[1][2] and F.referenced_column(it[1], c) == ci.primary:
                    d = it[1][3]
                    break
            if d is not None:
                out.append((r, d))
        out.sort()
        return out

    @staticmethod
    def _runs(deltas):
        runs = []
        for r, d in deltas:
            if runs and runs[-1][0] == d:
                runs[-1][2] = r
                runs[-1][3] += 1
            else:
                runs.append([d, r, r, 1])
        # kurze Ausreißer zwischen gleich verschobenen Blöcken schlucken
        changed = True
        while changed:
            changed = False
            for i in range(1, len(runs) - 1):
                if runs[i][3] <= 2 and runs[i - 1][0] == runs[i + 1][0] != runs[i][0]:
                    runs[i - 1][2] = runs[i + 1][2]
                    runs[i - 1][3] += runs[i][3] + runs[i + 1][3]
                    del runs[i:i + 2]
                    changed = True
                    break
        return runs

    def _place_score(self, ci, value, target, exp_cache):
        if target < FIRST_ROW:
            return -50
        e = exp_cache(target)
        if F.is_blank(e):
            s = 1
        elif isinstance(e, F.XLError) or e is F.UNKNOWN:
            s = 0
        elif F.same_value(value, e):
            s = 4
        else:
            s = -2
        st = _stems(value)
        if st and any(x in self.row_text(ci.sheet, target, ci.col) for x in st):
            s += 1
        return s

    def analyze_row_column(self, ci):
        book = self.book
        sheet, col = ci.sheet, ci.col
        cells = book.cells[sheet]
        content_rows = sorted(r for (r, c), raw in cells.items()
                              if c == col and r >= FIRST_ROW and not (raw[0] == "v" and raw[1] in (None, "")))
        if not content_rows:
            ci.decisions = {}
            return
        exp_memo = {}

        def exp(t):
            if t not in exp_memo:
                exp_memo[t] = self.expected(ci, t)
            return exp_memo[t]

        runs = self._runs(self._deltas(ci))
        blocks = [(d, a, b) for d, a, b, n in runs] or [(0, content_rows[0], content_rows[-1])]
        # Grenzen zwischen Blöcken bestimmen
        bounds = []
        for i in range(len(blocks) - 1):
            da, _, last_a = blocks[i]
            db, first_b, _ = blocks[i + 1]
            best, best_score = first_b, None
            for b in range(last_a + 1, first_b + 1):
                score = self._boundary_score(ci, b, da, db, last_a, first_b, exp)
                if best_score is None or score > best_score:
                    best, best_score = b, score
            bounds.append(best)

        def delta_of(r):
            for i, b in enumerate(bounds):
                if r < b:
                    return blocks[i][0]
            return blocks[-1][0]

        shifted_blocks = []
        for i, (d, a, b) in enumerate(blocks):
            start = bounds[i - 1] if i > 0 else content_rows[0]
            end = bounds[i] - 1 if i < len(bounds) else content_rows[-1]
            if d != 0:
                shifted_blocks.append((d, start, end))
        ci.shifted_blocks = shifted_blocks
        if shifted_blocks:
            for d, s, e in shifted_blocks:
                self.notes.append(
                    f"{sheet}, Spalte {_letters(col)} ({ci.header}): Zeilen {s}–{e} sind um "
                    f"{abs(d)} Zeile(n) nach {'unten' if d < 0 else 'oben'} verrutscht "
                    f"(Inhalt gehört jeweils {abs(d)} Zeile(n) {'höher' if d < 0 else 'tiefer'})."
                )

        # Inhalte den Zielzeilen zuordnen
        arrivals = collections.defaultdict(list)
        for r in content_rows:
            d = delta_of(r)
            t = r + d
            if t < FIRST_ROW:
                t = r
            arrivals[t].append(r)
        lost = {}
        chosen = {}
        for t, srcs in arrivals.items():
            if len(srcs) == 1:
                chosen[t] = srcs[0]
                continue
            vals = [s for s in srcs if cells[(s, col)][0] == "v" and not F.is_blank(cells[(s, col)][1])]
            if not vals:
                chosen[t] = srcs[0]
                continue
            vals.sort(key=lambda s: -self._place_score(ci, cells[(s, col)][1], t, exp))
            chosen[t] = vals[0]
            lost[t] = vals[1:]

        mr = book.dims[sheet][0]
        rows = sorted(set(content_rows) | set(chosen))
        # Zeilen mit Schlüssel, aber ohne Inhalt in dieser Spalte
        for (r, c), raw in cells.items():
            if c == ci.primary and r >= FIRST_ROW and raw[0] == "v" and not F.is_blank(raw[1]):
                rows.append(r)
        decisions = {}
        for t in sorted(set(rows)):
            orig = cells.get((t, col))
            src = chosen.get(t)
            srcraw = cells.get((src, col)) if src is not None else None
            dec = self._decide(ci, t, orig, src, srcraw, exp)
            if dec is None:
                continue
            if t in lost:
                dec["lost"] = [(s, cells[(s, col)][1]) for s in lost[t]]
            decisions[t] = dec
        ci.decisions = decisions

    def _boundary_score(self, ci, b, da, db, last_a, first_b, exp):
        cells = self.book.cells[ci.sheet]
        col = ci.col
        k = max(abs(da), abs(db)) + 1
        lo, hi = last_a + 1 - k, first_b + k
        targets = collections.defaultdict(list)
        score = 0
        for r in range(max(FIRST_ROW, lo), hi + 1):
            raw = cells.get((r, col))
            if raw is None or (raw[0] == "v" and F.is_blank(raw[1])):
                continue
            d = da if r < b else db
            t = r + d
            targets[t].append(raw[0])
            if raw[0] == "v" and last_a < r < first_b:
                score += self._place_score(ci, raw[1], t, exp)
        for t, kinds in targets.items():
            if len(kinds) > 1:
                nvals = kinds.count("v")
                score -= 100 * max(0, nvals - 1) if nvals else 1
                if nvals and "f" in kinds:
                    score -= 1
        return score

    def _decide(self, ci, t, orig, src, srcraw, exp):
        """Neuer Inhalt für Zelle (t, Spalte) + Begründung."""
        canon = self.canon_formula(ci, t, own=srcraw[1] if srcraw and srcraw[0] == "f" else
                                   (orig[1] if orig and orig[0] == "f" else None))
        moved = src is not None and src != t
        e = exp(t)
        key = self.book.get(ci.sheet, t, ci.primary)
        key_blank = key is None or (key[0] == "v" and F.is_blank(key[1]))
        dec = {"orig": orig, "src": src, "moved": moved, "expected": e, "canon": canon}
        if srcraw is not None and srcraw[0] == "f":
            items, _ = F.template(srcraw[1], src, ci.col)
            if not F.structure_matches(F.structure(items), ci.dom):
                # fremde Formel: unverändert mitnehmen
                if not moved:
                    return None
                dec.update(new=NewContent("formula", formula=srcraw[1]), reason="verschiebung")
                return dec
            new = NewContent("formula", formula=canon)
            if orig and orig[0] == "f" and orig[1] == canon:
                return None
            dec.update(new=new, reason="bezug")
            # Einzelner Ausreißer außerhalb eines verrutschten Blocks: Würde die korrigierte
            # Formel einen bisher angezeigten Text leeren, bleibt dieser als Handeintrag erhalten.
            in_block = any(min(s, s + d) <= t <= max(e_, e_ + d) for d, s, e_ in getattr(ci, "shifted_blocks", []))
            old_shown = self.book.cached.get(ci.sheet, {}).get((t, ci.col)) if orig and orig[0] == "f" else None
            if (not moved and not in_block and isinstance(old_shown, str) and old_shown.strip()
                    and F.is_blank(e) and not old_shown.startswith("#")):
                dec.update(new=NewContent("value", value=old_shown), alt=new, preserved=old_shown)
            return dec
        if srcraw is not None and srcraw[0] == "v":
            v = srcraw[1]
            if isinstance(v, str) and v.strip() == "":
                srcraw = None  # Leerzeichen wie leer behandeln
                dec["whitespace"] = True
            else:
                if not F.is_blank(e) and not isinstance(e, F.XLError) and e is not F.UNKNOWN and F.same_value(v, e):
                    dec.update(new=NewContent("formula", formula=canon), reason="wert_gleich")
                    return dec
                conflict = not (F.is_blank(e) or isinstance(e, F.XLError) or e is F.UNKNOWN)
                newc = NewContent("value", value=v, src=(ci.sheet, src, ci.col))
                if moved:
                    dec.update(new=newc, reason="verschiebung", conflict=conflict)
                    return dec
                if conflict:
                    dec.update(new=None, reason="konflikt", conflict=True, value=v)
                    return dec
                return None
        # nichts kommt an
        if orig is not None and orig[0] == "f":
            new = NewContent("formula", formula=canon)
            if orig[1] == canon:
                return None
            dec.update(new=new, reason="bezug")
            return dec
        if not key_blank and not F.is_blank(e) and e is not F.UNKNOWN and not isinstance(e, F.XLError):
            dec.update(new=NewContent("formula", formula=canon),
                       reason="leerwert" if dec.get("whitespace") and not moved else "fehlend")
            return dec
        if orig is not None and not (orig[0] == "v" and orig[1] in (None,)):
            if dec.get("whitespace") and not moved:
                return None  # Leerzeichen ohne Kürzel: nichts zu tun
            dec.update(new=NewContent("empty"), reason="verschiebung" if orig[0] == "v" else "bezug")
            return dec
        return None

    # ------------------------------------------------------------------ Einträge bilden
    def _code_table(self, sheet, group):
        """Für eine Schlüsselspalte: Code -> Ergebnisse der abhängigen Spalten."""
        key = (sheet, group[0].primary)
        if key in getattr(self, "_code_tables", {}):
            return self._code_tables[key]
        self._code_tables = getattr(self, "_code_tables", {})
        cands = []
        for ci in group:
            for it in ci.dom_items:
                if it[0] == "X":
                    p = F.parse_ref(it[1])
                    if p and p[0] and p[2] is not None:
                        lsheet = next((s for s in self.book.order if s.casefold() == p[0].casefold()), None)
                        if lsheet:
                            r1, r2 = p[1][3], p[2][3]
                            c1 = p[1][1]
                            for r in range(r1, r2 + 1):
                                v = self.book.shown(lsheet, r, c1)
                                if not F.is_blank(v) and v not in cands:
                                    cands.append(v)
                    break
        table = []
        if cands:
            ov = {}
            ev = F.Evaluator(self.book, overrides=ov, index_cache=self.ev.index_cache, memo=self.ev.memo)
            probe = self.book.dims[sheet][0] + 5
            for code in cands:
                ov.clear()
                ov[(sheet, probe, group[0].primary)] = ("v", code)
                res = tuple(ev.formula(self.canon_formula(ci, probe), sheet, probe, ci.col) for ci in group)
                table.append((code, res))
        self._code_tables[key] = table
        return table

    def build_row_items(self):
        book = self.book
        groups = collections.defaultdict(list)
        for ci in self.colinfos:
            if ci.kind == "row" and hasattr(ci, "decisions"):
                groups[(ci.sheet, ci.primary)].append(ci)
        for (sheet, primary), cis in groups.items():
            rows = sorted(set(t for ci in cis for t in ci.decisions))
            for t in rows:
                decs = [(ci, ci.decisions[t]) for ci in cis if t in ci.decisions]
                conflicts = [(ci, d) for ci, d in decs if d.get("conflict")]
                ctx = self.context(sheet, t)
                keyv = F.display(book.shown(sheet, t, primary))
                ctx[book.header(sheet, primary)] = keyv
                # unstrittige Reparaturen immer als eigene Einträge
                for ci, d in decs:
                    if not d.get("conflict"):
                        self._simple_item(ci, t, d, ctx)
                if conflicts:
                    self._conflict_item(sheet, primary, cis, t, decs, ctx)

    def _new_preview(self, ci, t, new, d):
        if new is None or new.kind == "empty":
            return "(leer)"
        if new.kind == "value":
            return f"„{F.display(new.value)}“ (fest)"
        e = d.get("expected")
        refs = F.ref_rows(new.formula, t, ci.col)
        tgt = f"{_letters(refs[0][0])}{t + refs[0][1]}" if refs else ""
        return f"{F.display(e) or '(leer)'}  [Formel→{tgt}]"

    def _reason_text(self, ci, t, d):
        r = d["reason"]
        col = f"{_letters(ci.col)}{t}"
        if r == "verschiebung":
            if d["new"] is not None and d["new"].kind == "value":
                return (f"Handeintrag aus {_letters(ci.col)}{d['src']} gehört zu Zeile {t} – "
                        f"die Spalte „{ci.header}“ war verrutscht.")
            if d["new"] is not None and d["new"].kind == "formula":
                return (f"Der Inhalt von {col} gehört zu einer Nachbarzeile und wird dorthin verschoben; "
                        f"hier wird die Formel wiederhergestellt.")
            return f"Der Inhalt von {col} gehört zu einer Nachbarzeile und wird dorthin verschoben."
        if r == "bezug":
            if d["new"].kind == "empty":
                return f"Formel in {col} gehört zu keiner Datenzeile."
            return f"Formel in {col} wird auf die eigene Zeile {t} bezogen."
        if r == "fehlend":
            return f"In {col} fehlt die Formel, obwohl in Spalte {_letters(ci.primary)} ein Eintrag steht."
        if r == "wert_gleich":
            extra = f" (aus {_letters(ci.col)}{d['src']} hierher verschoben)" if d.get("moved") else ""
            return f"In {col} steht ein fester Wert{extra}, der genau dem Formelergebnis entspricht – Formel wird wiederhergestellt."
        if r == "leerwert":
            return f"In {col} stehen nur Leerzeichen statt der Formel."
        return r

    def _simple_item(self, ci, t, d, ctx):
        new = d["new"]
        if new is None:
            return
        key = (ci.sheet, t, ci.col)
        reason = d["reason"]
        if reason == "wert_gleich" and d.get("moved"):
            reason = "verschiebung"
        old = _describe_raw(self.book, ci.sheet, t, ci.col)
        preview = self._new_preview(ci, t, new, d)
        detail = self._reason_text(ci, t, d)
        if d.get("lost"):
            detail += " ACHTUNG: weitere Handeinträge wären hier gelandet: " + ", ".join(
                f"{_letters(ci.col)}{s}=„{F.display(v)}“" for s, v in d["lost"])
        options = [Option("Reparieren", {key: new}, preview)]
        if d.get("alt") is not None:
            options = [Option("Angezeigten Text als Handeintrag behalten", {key: new}, preview),
                       Option("Formel korrigieren (Feld wird leer)", {key: d["alt"]},
                              self._new_preview(ci, t, d["alt"], d))]
            detail += (f" Die korrigierte Formel ergäbe hier nichts, bisher wurde „{d['preserved']}“ angezeigt "
                       f"– dieser Text bleibt deshalb als Handeintrag erhalten (bitte prüfen).")
        self._new_item(
            cat=reason, sheet=ci.sheet, row=t, cols=[ci.col],
            summary=f"{ci.header}: {old} → {preview}", detail=detail, old_text=old,
            options=options, context=dict(ctx),
        )

    def _conflict_item(self, sheet, primary, cis, t, decs, ctx):
        """Ein Eintrag je Zeile und Schlüsselspalte für Handeinträge, die dem Kürzel/Code widersprechen."""
        book = self.book
        conf = [(ci, d) for ci, d in decs if d.get("conflict")]
        keep_edits, formula_edits = {}, {}
        moved_any = False
        lines = []
        shown = {}
        for ci, d in conf:
            key = (sheet, t, ci.col)
            v = d["new"].value if d.get("new") is not None else d["value"]
            shown[ci.col] = v
            if d.get("new") is not None:  # verschobener Handeintrag
                keep_edits[key] = d["new"]
                moved_any = True
                lines.append(f"„{F.display(v)}“ stand in {_letters(ci.col)}{d['src']} und gehört zu dieser Zeile "
                             f"(Spalte „{ci.header}“ war verrutscht).")
            lines.append(f"{ci.header}: Handeintrag „{F.display(v)}“, das Kürzel/der Code ergibt aber "
                         f"„{F.display(d['expected'])}“.")
            formula_edits[key] = NewContent("formula", formula=d["canon"])
        keep_prev = "; ".join(f"„{F.display(shown[ci.col])}“ (fest)" for ci, d in conf)
        form_prev = "; ".join(f"{F.display(d['expected'])} [Formel]" for ci, d in conf)
        options = []
        if moved_any:
            options.append(Option("Handeintrag übernehmen", keep_edits, keep_prev))
        options.append(Option("Formel einsetzen (Handeintrag verwerfen)", formula_edits, form_prev))
        # Gibt es genau ein Kürzel/einen Code, das/der genau diese Werte liefert?
        table = self._code_table(sheet, cis)
        if table:
            checks = []
            for ci in cis:
                if ci.col in shown:
                    checks.append(("eq", shown[ci.col]))
                    continue
                d = ci.decisions.get(t)
                raw = book.get(sheet, t, ci.col)
                if d is not None and d.get("new") is not None and d["new"].kind == "value":
                    checks.append(("manual", d["new"].value))
                elif d is None and raw is not None and raw[0] == "v" and not F.is_blank(raw[1]):
                    checks.append(("manual", raw[1]))
                else:
                    checks.append(("any", None))
            matches = []
            for code, res in table:
                ok = True
                for (mode, want), got in zip(checks, res):
                    if mode == "eq" and not F.same_value(got, want):
                        ok = False
                    elif mode == "manual" and not (F.is_blank(got) or F.same_value(got, want)):
                        ok = False
                    if not ok:
                        break
                if ok:
                    matches.append(code)
            if len(matches) == 1 and not F.same_value(matches[0], book.shown(sheet, t, primary)):
                code = matches[0]
                ed = dict(formula_edits)
                ed[(sheet, t, primary)] = NewContent("value", value=code)
                options.append(Option(
                    f"{book.header(sheet, primary)} auf „{F.display(code)}“ ändern (Werte bleiben, als Formel)", ed,
                    f"{book.header(sheet, primary)} „{F.display(code)}“ → {keep_prev.replace(' (fest)', '')} [Formel]"))
                lines.append(f"Vorschlag: {book.header(sheet, primary)} „{F.display(code)}“ liefert genau diese Werte.")
        old_parts = []
        for ci, d in conf:
            old_parts.append(f"{ci.header}: " + (_describe_raw(book, sheet, t, ci.col) if moved_any
                                                 else f"„{F.display(shown[ci.col])}“ (fest)"))
        old = "; ".join(old_parts)
        self._new_item(
            cat="verschiebung" if moved_any else "konflikt", sheet=sheet, row=t, cols=[ci.col for ci, d in conf],
            summary=f"{book.header(sheet, primary)} „{F.display(book.shown(sheet, t, primary))}“ – " + old,
            detail=" ".join(lines), old_text=old, options=options, selected=0,
            apply=moved_any, context=dict(ctx),
        )

    # ------------------------------------------------------------------ Übertragsformeln
    def analyze_carry_column(self, ci):
        cells = self.book.cells[ci.sheet]
        edits = {}
        rows = []
        for (r, c), raw in sorted(cells.items()):
            if c != ci.col or raw[0] != "f" or r < FIRST_ROW:
                continue
            try:
                items, _ = F.template(raw[1], r, c)
            except Exception:
                continue
            if not F.structure_matches(F.structure(items), ci.dom):
                continue
            if _canon_cmp(items) == _canon_cmp(ci.canon):
                continue
            newf = F.render_with_items(raw[1], r, c, ci.canon)
            if newf != raw[1]:
                edits[(ci.sheet, r, c)] = NewContent("formula", formula=newf)
                rows.append(r)
        if not edits:
            return
        nref = sum(1 for r in rows if "#REF!" in cells[(r, ci.col)][1].upper())
        shown_ref = sum(1 for (r, c), v in self.book.cached.get(ci.sheet, {}).items()
                        if c == ci.col and isinstance(v, str) and v.startswith("#REF"))
        detail = (f"{len(rows)} Übertragsformeln in Spalte {_letters(ci.col)} („{ci.header}“) holen ihren Wert "
                  f"nicht aus der Zeile direkt darüber ({nref} davon mit #REF!). Aktuell zeigen {shown_ref} Zellen "
                  f"#REF!. Nach der Korrektur wird der jeweils oben eingetragene Wert nach unten weitergegeben – "
                  f"bitte prüfen, ob dort überall der richtige Name/Wert steht. Zeilen: "
                  + ", ".join(str(r) for r in rows[:60]) + (" …" if len(rows) > 60 else ""))
        self._new_item(
            cat="uebertrag", sheet=ci.sheet, row=rows[0], cols=[ci.col],
            summary=f"{ci.header}: {len(rows)} Übertragsformeln korrigieren", detail=detail,
            old_text=f"{len(rows)} Formeln", options=[Option("Alle korrigieren", edits, "Bezug auf Zeile darüber")],
            context={},
        )

    # ------------------------------------------------------------------ Summenzeilen
    _SUM_RE = re.compile(r"^\s*SUM\(\s*(\$?)([A-Z]{1,3})(\$?)(\d+)\s*:\s*(\$?)([A-Z]{1,3})(\$?)(\d+)\s*\)\s*$", re.I)

    def check_sums(self, sheet):
        cells = self.book.cells[sheet]
        for (r, c), raw in sorted(cells.items()):
            if raw[0] != "f":
                continue
            m = self._SUM_RE.match(raw[1])
            if not m:
                continue
            col_l = m.group(2).upper()
            if col_l != m.group(6).upper() or col_l != _letters(c):
                continue
            a, b = int(m.group(4)), int(m.group(8))
            if not (a < r and b < r - 1):
                continue
            missing = [rr for rr in range(b + 1, r)
                       if (rr, c) in cells and cells[(rr, c)][0] == "v" and isinstance(cells[(rr, c)][1], (int, float))]
            if not missing:
                continue
            newf = f"SUM({m.group(1)}{col_l}{m.group(3)}{a}:{m.group(5)}{col_l}{m.group(7)}{r - 1})"
            ov = {(sheet, r, c): ("f", newf)}
            newv = F.Evaluator(Overlay(self.book, ov)).cell(sheet, r, c)
            oldv = self.book.cached.get(sheet, {}).get((r, c))
            self._new_item(
                cat="summe", sheet=sheet, row=r, cols=[c],
                summary=f"Summe {_letters(c)}{r}: {raw[1]} → {newf}",
                detail=(f"Die Summenformel in {_letters(c)}{r} endet bei Zeile {b}; die Zeilen {b + 1}–{r - 1} "
                        f"({len(missing)} Einträge) fehlen. Summe alt {F.display(oldv)}, neu {F.display(newv)}."),
                old_text=f"{F.display(oldv)}  [={raw[1]}]",
                options=[Option("Summe erweitern", {(sheet, r, c): NewContent("formula", formula=newf)},
                                f"{F.display(newv)}  [={newf}]")],
                context=self.context(sheet, r),
            )

    # ------------------------------------------------------------------ Fremdformeln
    def check_foreign(self, sheet, infos):
        if not infos:
            return
        formula_cols = {ci.col for ci in infos}
        doms = {ci.dom: ci for ci in infos}
        cells = self.book.cells[sheet]
        for (r, c), raw in sorted(cells.items()):
            if raw[0] != "f" or r < FIRST_ROW or c in formula_cols:
                continue
            try:
                items, _ = F.template(raw[1], r, c)
            except Exception:
                continue
            s = F.structure(items)
            src = None
            for dom, ci in doms.items():
                if F.structure_matches(s, dom):
                    src = ci
                    break
            if src is None:
                continue
            cached = self.book.cached.get(sheet, {}).get((r, c))
            if F.is_blank(cached):
                new = NewContent("empty")
                prev = "(leer)"
            else:
                new = NewContent("value", value=cached)
                prev = f"„{F.display(cached)}“ (fest)"
            hdr = self.book.header(sheet, c)
            self._new_item(
                cat="fremdformel", sheet=sheet, row=r, cols=[c],
                summary=f"{hdr}: Formel aus Spalte „{src.header}“ entfernen",
                detail=(f"In {_letters(c)}{r} (Spalte „{hdr}“) steht eine Formel, die eigentlich zur Spalte "
                        f"„{src.header}“ gehört (vermutlich versehentlich kopiert). Sie wird entfernt; der angezeigte "
                        f"Wert bleibt gleich."),
                old_text=_describe_raw(self.book, sheet, r, c),
                options=[Option("Formel entfernen", {(sheet, r, c): new}, prev)],
                context=self.context(sheet, r),
            )

    # ------------------------------------------------------------------ Nachschlagebereiche
    def check_ranges(self, infos):
        seen = set()
        for ci in infos:
            for it in ci.dom_items:
                if it[0] != "X":
                    continue
                p = F.parse_ref(it[1])
                if not p or not p[0] or p[2] is None:
                    continue
                txt = it[1]
                if txt in seen:
                    continue
                seen.add(txt)
                lsheet = next((s for s in self.book.order if s.casefold() == p[0].casefold()), None)
                if lsheet is None:
                    continue
                c1, r1, r2 = p[1][1], p[1][3], p[2][3]
                last = max([r for (r, c), raw in self.book.cells[lsheet].items()
                            if c == c1 and raw[0] == "v" and not F.is_blank(raw[1])] or [0])
                if last <= r2:
                    continue
                new_end = last + 100
                e2 = p[2]
                old_end_txt = ("$" if e2[0] else "") + _letters(e2[1]) + ("$" if e2[2] else "") + str(r2)
                new_end_txt = ("$" if e2[0] else "") + _letters(e2[1]) + ("$" if e2[2] else "") + str(new_end)
                pattern = re.compile(re.escape(txt.split("!")[0]) + "!" +
                                     re.escape(txt.split("!")[1].split(":")[0]) + ":" + re.escape(old_end_txt) +
                                     r"(?![0-9])", re.I)
                repl = txt.split("!")[0] + "!" + txt.split("!")[1].split(":")[0] + ":" + new_end_txt
                n_beyond = last - r2
                self._new_item(
                    cat="bereich", sheet=ci.sheet, row=0, cols=[],
                    summary=f"{txt} → bis Zeile {new_end} erweitern",
                    detail=(f"Die Liste „{lsheet}“ ist inzwischen {last} Zeilen lang, die Formeln suchen aber nur bis "
                            f"Zeile {r2}. {n_beyond} Einträge werden deshalb nicht gefunden (#N/A). Der Bereich wird in "
                            f"allen Formeln der Mappe auf Zeile {new_end} erweitert."),
                    old_text=txt, options=[Option("Bereich erweitern", {}, repl, transform=(pattern, repl))],
                    context={},
                )

    # ------------------------------------------------------------------ Listen
    def check_lists(self):
        groups = collections.defaultdict(list)
        for ci in self.colinfos:
            if ci.kind == "row" and hasattr(ci, "decisions"):
                groups[(ci.sheet, ci.primary)].append(ci)
        for (sheet, primary), cis in groups.items():
            ci = cis[0]
            unknown = collections.OrderedDict()
            for (r, c), raw in self.book.cells[sheet].items():
                if c != primary or r < FIRST_ROW or raw[0] != "v" or F.is_blank(raw[1]):
                    continue
                e = self.expected(ci, r)
                if isinstance(e, F.XLError):
                    unknown.setdefault(F.display(raw[1]), []).append(r)
            for code, rows in unknown.items():
                rows.sort()
                hdr = self.book.header(sheet, primary)
                self._new_item(
                    cat="unbekannt", sheet=sheet, row=rows[0], cols=[primary],
                    summary=f"{hdr} „{code}“ steht nicht in der Liste ({len(rows)}×)",
                    detail=(f"„{code}“ (Spalte {_letters(primary)}, „{hdr}“) wird in der Nachschlageliste nicht gefunden "
                            f"– die Formeln zeigen deshalb #N/A bzw. nichts. Zeilen: "
                            + ", ".join(str(r) for r in rows[:40]) + (" …" if len(rows) > 40 else "")
                            + ". Bitte den Eintrag korrigieren oder die Liste ergänzen."),
                    old_text=code, options=[], apply=False, context=self.context(sheet, rows[0]),
                )


    # ------------------------------------------------------------------ Aktivitätsnummer
    def check_activity(self, sheet):
        mr, mc = self.book.dims[sheet]
        col = None
        for c in range(1, mc + 1):
            if "aktivit" in self.book.header(sheet, c).casefold():
                col = c
                break
        if col is None:
            return
        groups = collections.OrderedDict()
        for r in range(FIRST_ROW, mr + 1):
            raw = self.book.get(sheet, r, col)
            if raw is None or raw[0] != "v" or F.is_blank(raw[1]):
                continue
            groups.setdefault(raw[1], []).append(r)
        if len(groups) < 2:
            return
        dom = max(groups, key=lambda k: len(groups[k]))
        if len(groups[dom]) < 10:
            return
        digits = lambda v: re.findall(r"\d+", str(v))
        hdr = self.book.header(sheet, col)
        for val, rows in groups.items():
            if val == dom:
                continue
            same_number = digits(val) == digits(dom)
            kind = "andere Schreibweise" if same_number else "andere Nummer"
            edits = {(sheet, r, col): NewContent("value", value=dom) for r in rows}
            self._new_item(
                cat="aktivitaet", sheet=sheet, row=rows[0], cols=[col],
                summary=f"{hdr} „{F.display(val)}“ ({len(rows)}×, {kind}) → „{F.display(dom)}“",
                detail=(f"In Spalte {_letters(col)} („{hdr}“) steht {len(rows)}× „{F.display(val)}“ statt "
                        f"„{F.display(dom)}“ ({kind}). "
                        + ("Einzelne, fortlaufend hochgezählte Nummern entstehen oft beim Herunterziehen einer Zelle. "
                           if not same_number else "")
                        + "Nur vereinheitlichen, wenn die Funde wirklich zu dieser Aktivität gehören. Zeilen: "
                        + ", ".join(str(r) for r in rows[:40]) + (" …" if len(rows) > 40 else "")),
                old_text=f"„{F.display(val)}“", options=[Option("Vereinheitlichen", edits, f"„{F.display(dom)}“")],
                context=self.context(sheet, rows[0]),
            )

    # ------------------------------------------------------------------ Warnmarkierung
    def warning_rules(self, infos):
        """Bedingte Formatierungen: rot, wenn Wert ≠ Ergebnis aus Kürzel/Code bzw. Kürzel/Code unbekannt.

        Bezüge auf andere Blätter laufen über INDIRECT(), damit die Regeln auch in
        Google Tabellen funktionieren (dort sind direkte Blattbezüge in Regeln verboten).
        """
        rules = []
        keys_done = set()
        for ci in infos:
            if ci.kind != "row" or not any(it[0] == "X" for it in ci.dom_items):
                continue
            f = self.canon_formula(ci, FIRST_ROW)
            out = []
            for t in F.tokenize(f):
                if t.type == F.Token.OPERAND and t.subtype == F.Token.RANGE and "!" in t.value:
                    out.append('INDIRECT("' + t.value.replace('"', '""') + '")')
                else:
                    out.append(t.value)
            expr = "".join(out)
            expr = expr[1:] if expr.startswith("=") else expr
            mr = self.book.dims[ci.sheet][0]
            last = max(mr, FIRST_ROW) + 1000
            own = f"{_letters(ci.col)}{FIRST_ROW}"
            val = f'IFERROR(({expr})&"","")'
            rules.append({
                "sheet": ci.sheet, "sqref": f"{_letters(ci.col)}{FIRST_ROW}:{_letters(ci.col)}{last}",
                "formula": f'AND({val}<>"",TRIM({own}&"")<>TRIM({val}))',
                "label": f"{ci.sheet}: „{ci.header}“ passt nicht zu „{self.book.header(ci.sheet, ci.primary)}“",
            })
            if (ci.sheet, ci.primary) not in keys_done:
                keys_done.add((ci.sheet, ci.primary))
                key = f"{_letters(ci.primary)}{FIRST_ROW}"
                rules.append({
                    "sheet": ci.sheet,
                    "sqref": f"{_letters(ci.primary)}{FIRST_ROW}:{_letters(ci.primary)}{last}",
                    "formula": f'AND(LEN({key}&"")>0,ISERROR({expr}))',
                    "label": f"{ci.sheet}: „{self.book.header(ci.sheet, ci.primary)}“ steht nicht in der Liste",
                })
        return rules

    def check_warnings(self, infos):
        import fl_xlsx
        rules = self.warning_rules(infos)
        if not rules:
            return
        try:
            present = fl_xlsx.existing_cf_formulas(self.book.path)
        except Exception:
            present = {}
        todo = [r for r in rules if fl_xlsx.norm_cf(r["formula"]) not in present.get(r["sheet"], set())]
        if not todo:
            return
        detail = ("Fügt der Liste eine bedingte Formatierung hinzu: Zellen werden hellrot mit dunkelroter Schrift "
                  "markiert, sobald etwas nicht zusammenpasst – z. B. das Material nicht zum Kürzel, die Ansprache "
                  "nicht zum Kürzel, die Datierung nicht zum Datkode, oder ein Kürzel/Code steht nicht in der Liste. "
                  "Gilt auch für neu eingetragene Zeilen und funktioniert in Excel, LibreOffice und Google Tabellen. "
                  "Absichtliche Handeinträge, die vom Kürzel abweichen, werden ebenfalls markiert. Regeln: "
                  + "; ".join(r["label"] for r in todo))
        self._new_item(
            cat="warnung", sheet=todo[0]["sheet"], row=0, cols=[],
            summary=f"{len(todo)} Prüfregeln (rot markieren) einbauen",
            detail=detail, old_text="keine Warnmarkierung",
            options=[Option("Warnmarkierung einbauen", {}, "rote Markierung bei Unstimmigkeit", features=todo)],
            context={},
        )


def _canon_cmp(items):
    return tuple(it for it in items if it[0] in ("R", "E"))


def analyze(path_or_book, progress=None):
    book = path_or_book if isinstance(path_or_book, Book) else Book.load(path_or_book, progress)
    return Analyzer(book, progress).run()


# =========================================================================== Anwenden
def collect_edits(analysis):
    """Alle Zelländerungen der ausgewählten Einträge (in Kategorie-Reihenfolge)."""
    edits = {}
    transforms = []
    order = {k: i for i, k in enumerate(CATEGORIES)}
    for it in sorted(analysis.items, key=lambda x: (order.get(x.cat, 99), x.id)):
        if not it.apply or not it.options:
            continue
        opt = it.options[it.selected]
        edits.update(opt.edits)
        if opt.transform:
            transforms.append(opt.transform)
    if transforms:
        book = analysis.book
        for sheet in book.order:
            for (r, c), raw in book.cells[sheet].items():
                key = (sheet, r, c)
                cur = edits.get(key)
                if cur is not None:
                    if cur.kind != "formula":
                        continue
                    f = cur.formula
                elif raw[0] == "f":
                    f = raw[1]
                else:
                    continue
                g = f
                for pat, repl in transforms:
                    g = pat.sub(repl, g)
                if g != f:
                    edits[key] = NewContent("formula", formula=g, src=cur.src if cur else None)
    return edits


def collect_features(analysis):
    feats = []
    for it in analysis.items:
        if it.apply and it.options and it.options[it.selected].features:
            feats.extend(it.options[it.selected].features)
    # ggf. erweiterte Nachschlagebereiche auch in den Regeln verwenden
    transforms = [it.options[it.selected].transform for it in analysis.items
                  if it.apply and it.options and it.options[it.selected].transform]
    if transforms:
        for f in feats:
            for pat, repl in transforms:
                f["formula"] = pat.sub(repl, f["formula"])
    return feats


def _strict_equal(a, b):
    if a is F.UNKNOWN or b is F.UNKNOWN:
        return a is b
    if isinstance(a, bool) or isinstance(b, bool):
        return type(a) is type(b) and a == b
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) < 1e-9
    if a is F.EMPTY or b is F.EMPTY:
        return a is b
    return type(a) is type(b) and a == b


def compute_results(book, edits, progress=None):
    """Neue Formelergebnisse: für geänderte Zellen und alle davon abhängigen Zellen."""
    raw_edits = {k: v.raw() for k, v in edits.items()}
    ov = Overlay(book, raw_edits)
    ev_new = F.Evaluator(ov)
    ev_old = F.Evaluator(book)
    results = {}
    for sheet in book.order:
        if progress:
            progress(f"Berechne {sheet} …")
        keys = set(k for k, raw in book.cells[sheet].items() if raw[0] == "f")
        keys |= set((r, c) for (s, r, c), v in edits.items() if s == sheet and v.kind == "formula")
        for (r, c) in sorted(keys):
            key = (sheet, r, c)
            raw = ov.get(sheet, r, c)
            if raw is None or raw[0] != "f":
                continue
            vn = ev_new.cell(sheet, r, c)
            if key in edits:
                results[key] = vn
                continue
            vo = ev_old.cell(sheet, r, c)
            if not _strict_equal(vn, vo):
                results[key] = vn
    return results


MARK_REPAIRED, MARK_ERROR, MARK_HINT = "C6EFCE", "FFC7CE", "FCE4D6"   # grün / hellrot / pfirsich


def collect_marks(analysis, repair=True):
    """Zellen der Befunde farbig markieren: grün = repariert, hellrot = Fehler offen,
    pfirsich = Hinweis / Entscheidung offen."""
    rank = {MARK_ERROR: 3, MARK_HINT: 2, MARK_REPAIRED: 1}
    marks = {}
    for it in analysis.items:
        cells = set()
        if it.row and it.cols:
            cells |= {(it.sheet, it.row, c) for c in it.cols}
        if it.options:
            cells |= set(it.options[it.selected].edits)
        if not cells:
            continue
        kind = CATEGORIES.get(it.cat, ("", False, "info"))[2]
        if repair and it.apply and it.options:
            color = MARK_REPAIRED
        elif kind == "fix":
            color = MARK_ERROR
        else:
            color = MARK_HINT
        for k in cells:
            if rank[color] > rank.get(marks.get(k), 0):
                marks[k] = color
    return marks


def apply_and_save(analysis, out_path, progress=None, protocol=True, repair=True, mark=False):
    """Als neue Datei speichern.

    repair=True: die ausgewählten Reparaturen anwenden (repair=False: nichts ändern).
    mark=True:   alle Befund-Zellen farbig markieren (Inhalt bleibt, nur Füllfarbe)."""
    import fl_xlsx
    book = analysis.book
    say = progress or (lambda *a: None)
    edits = collect_edits(analysis) if repair else {}
    features = collect_features(analysis) if repair else []
    marks = collect_marks(analysis, repair) if mark else None
    say(f"{len(edits)} Zellen werden geändert – berechne Formelergebnisse …")
    results = compute_results(book, edits, say) if edits else {}
    say("Schreibe Datei …")
    fl_xlsx.write_patched(book.path, out_path, book, edits, results, features, marks)
    proto_path = None
    if protocol:
        proto_path = os.path.splitext(out_path)[0] + "_Protokoll.csv"
        write_protocol(analysis, proto_path, edits, results, repair=repair)
    return edits, results, proto_path


def write_protocol(analysis, path, edits=None, results=None, repair=True):
    book = analysis.book
    with open(path, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.writer(fh, delimiter=";")
        w.writerow(["Angewendet", "Kategorie", "Blatt", "Zeile", "Zelle(n)", "Stelle/Position/Kürzel",
                    "Vorher", "Nachher", "Erläuterung"])
        order = {k: i for i, k in enumerate(CATEGORIES)}
        for it in sorted(analysis.items, key=lambda x: (order.get(x.cat, 99), x.sheet, x.row)):
            applied = "ja" if (repair and it.apply and it.options) else ("Hinweis" if not it.options else "nein")
            ctx = ", ".join(f"{k}: {v}" for k, v in it.context.items())
            neu = it.new_text if it.options else ""
            if it.options and it.apply and repair:
                neu = it.options[it.selected].label + ": " + neu
            w.writerow([applied, CATEGORIES.get(it.cat, (it.cat,))[0], it.sheet, it.row or "ganze Mappe", it.cell_ref, ctx,
                        it.old_text, neu, it.detail])
        w.writerow([])
        w.writerow(["Erstellt", datetime.datetime.now().strftime("%d.%m.%Y %H:%M"), "Quelle", book.path])
        for n in analysis.notes:
            w.writerow(["Befund", n])
    return path


# =========================================================================== Kommandozeile
def _main(argv):
    import sys
    if len(argv) < 2:
        print("Aufruf: python fl_core.py EINGABE.xlsx [AUSGABE.xlsx]")
        return 2
    src = argv[1]
    out = argv[2] if len(argv) > 2 else os.path.splitext(src)[0] + "_repariert.xlsx"
    a = analyze(src, progress=lambda m: print("  ", m))
    print()
    for n in a.notes:
        print("Befund:", n)
    for cat, items in a.by_category().items():
        if items:
            on = sum(1 for i in items if i.apply and i.options)
            print(f"{CATEGORIES[cat][0]}: {len(items)} (angewendet: {on})")
    edits, results, proto = apply_and_save(a, out, progress=lambda m: print("  ", m))
    print(f"\n{len(edits)} Zellen geändert -> {out}\nProtokoll: {proto}")
    return 0


if __name__ == "__main__":
    import sys
    raise SystemExit(_main(sys.argv))
