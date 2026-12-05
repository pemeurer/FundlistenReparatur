# -*- coding: utf-8 -*-
# SPDX-License-Identifier: GPL-3.0-or-later
"""Formel-Werkzeuge für die Fundlisten-Reparatur.

* Zerlegen von Excel-Formeln (Tokenizer von openpyxl)
* relative Schablonen ("R1C1") zum Vergleichen von Formeln verschiedener Zeilen
* Neuschreiben von Bezügen
* ein kleiner Formel-Auswerter (IF, VLOOKUP, LEN, SUM, ...), damit die reparierte
  Datei sofort korrekte angezeigte Werte enthält, auch in Programmen, die beim
  Öffnen nicht neu berechnen.
"""
from __future__ import annotations

import math
import re
from functools import lru_cache

from openpyxl.formula.tokenizer import Token, Tokenizer
from openpyxl.utils import column_index_from_string, get_column_letter


# --------------------------------------------------------------------------- Werte
class _Empty:
    """Leere Zelle (verhält sich je nach Zusammenhang wie 0 oder "")."""
    __slots__ = ()

    def __repr__(self):
        return "LEER"

    def __bool__(self):
        return False


EMPTY = _Empty()


class _Unknown:
    """Wert konnte nicht berechnet werden (nicht unterstützte Funktion o. ä.)."""
    __slots__ = ()

    def __repr__(self):
        return "UNBEKANNT"


UNKNOWN = _Unknown()


class XLError:
    __slots__ = ("code",)

    def __init__(self, code):
        self.code = code

    def __eq__(self, other):
        return isinstance(other, XLError) and other.code == self.code

    def __hash__(self):
        return hash(("XLError", self.code))

    def __repr__(self):
        return self.code

    __str__ = __repr__


NA = XLError("#N/A")
VALUE = XLError("#VALUE!")
REF = XLError("#REF!")
DIV0 = XLError("#DIV/0!")
NAME = XLError("#NAME?")
NUM = XLError("#NUM!")
ERRORS = {e.code: e for e in (NA, VALUE, REF, DIV0, NAME, NUM, XLError("#NULL!"))}


class Unsupported(Exception):
    pass


def is_blank(v):
    return v is None or v is EMPTY or (isinstance(v, str) and v.strip() == "")


def fmt_num(n):
    if isinstance(n, bool):
        return "TRUE" if n else "FALSE"
    if isinstance(n, int):
        return str(n)
    if isinstance(n, float):
        if math.isfinite(n) and n.is_integer() and abs(n) < 1e15:
            return str(int(n))
        return "%.15g" % n
    return str(n)


def display(v):
    """Wert für die Anzeige in der Oberfläche."""
    if v is None or v is EMPTY:
        return ""
    if v is UNKNOWN:
        return "?"
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return fmt_num(v)
    if hasattr(v, "strftime"):
        try:
            return v.strftime("%d.%m.%Y")
        except Exception:
            return str(v)
    return str(v)


def same_value(a, b):
    """Gleichheit wie bei Excel-Vergleichen, aber tolerant bei Leerzeichen am Rand."""
    if is_blank(a) and is_blank(b):
        return True
    if isinstance(a, str) and isinstance(b, str):
        return a.strip().casefold() == b.strip().casefold()
    if isinstance(a, (int, float)) and isinstance(b, (int, float)) and not isinstance(a, bool) and not isinstance(b, bool):
        return abs(float(a) - float(b)) < 1e-9
    return a == b


# --------------------------------------------------------------------------- Bezüge
_REF_RE = re.compile(
    r"^(?:(?P<sheet>'(?:[^']|'')+'|[^!:'\s()]+)!)?"
    r"(?P<c1>\$?[A-Za-z]{1,3})(?P<r1>\$?\d+)"
    r"(?::(?P<c2>\$?[A-Za-z]{1,3})(?P<r2>\$?\d+))?$"
)


def _endpoint(col_txt, row_txt):
    cabs = col_txt.startswith("$")
    rabs = row_txt.startswith("$")
    return cabs, column_index_from_string(col_txt.lstrip("$").upper()), rabs, int(row_txt.lstrip("$"))


def parse_ref(text):
    """'J12' / 'Blatt!$A$2:$E$351' -> (blatt|None, (cabs,c,rabs,r), (…)|None) oder None."""
    m = _REF_RE.match(text)
    if not m:
        return None
    sheet = m.group("sheet")
    if sheet and sheet.startswith("'"):
        sheet = sheet[1:-1].replace("''", "'")
    e1 = _endpoint(m.group("c1"), m.group("r1"))
    e2 = _endpoint(m.group("c2"), m.group("r2")) if m.group("c2") else None
    return sheet, e1, e2


def render_endpoint(cabs, c, rabs, r):
    if c < 1 or r < 1 or c > 16384 or r > 1048576:
        return None
    return ("$" if cabs else "") + get_column_letter(c) + ("$" if rabs else "") + str(r)


@lru_cache(maxsize=20000)
def tokenize(formula):
    """Formel (mit oder ohne '=') -> Tupel von Tokens (ohne Leerraum-Tokens bleibt erhalten)."""
    if not formula.startswith("="):
        formula = "=" + formula
    tok = Tokenizer(formula)
    return tuple(tok.items)


def tokens_to_formula(tokens):
    return "".join(t.value for t in tokens)


# --------------------------------------------------------------------------- Schablonen
def template(formula, row, col):
    """Relative Schablone einer Formel.

    Liefert (items, positions):
      items: Tupel; Bezüge ohne Blattangabe werden relativ zu (row, col) gespeichert
      positions: Token-Indizes der Bezug-Items (für das spätere Neuschreiben)
    """
    items = []
    positions = []
    for i, t in enumerate(tokenize(formula)):
        if t.type == Token.WSPACE:
            continue
        if t.type == Token.OPERAND and t.subtype == Token.RANGE:
            p = parse_ref(t.value)
            if p and p[0] is None:
                def rel(e):
                    cabs, c, rabs, r = e
                    return (cabs, c if cabs else c - col, rabs, r if rabs else r - row)
                items.append(("R", rel(p[1]), rel(p[2]) if p[2] else None))
                positions.append(i)
            else:
                items.append(("X", t.value.upper()))
                positions.append(None)
        elif t.type == Token.OPERAND and t.subtype == Token.ERROR and t.value.upper() == "#REF!":
            items.append(("E",))
            positions.append(i)
        elif t.type == Token.FUNC:
            name = t.value.upper()
            if name.startswith("_XLFN."):
                name = name[6:]
            items.append(("T", name))
            positions.append(None)
        else:
            items.append(("T", t.value))
            positions.append(None)
    return tuple(items), tuple(positions)


def structure(items):
    """Schablone ohne relative Zeilenabstände einzelner Bezüge (zum Gruppieren)."""
    out = []
    for it in items:
        if it[0] == "R" and it[2] is None:
            cabs, c, rabs, r = it[1]
            out.append(("R", cabs, c, rabs, r if rabs else "*"))
        else:
            out.append(it)
    return tuple(out)


def structure_matches(s, dominant):
    """True, wenn s zur dominanten Struktur passt (#REF! darf für einen Bezug stehen)."""
    if len(s) != len(dominant):
        return False
    for a, b in zip(s, dominant):
        if a == b:
            continue
        if a == ("E",) and b[0] == "R":
            continue
        return False
    return True


def own_column(item_rel, col):
    cabs, c, _rabs, _r = item_rel
    return (cabs and c == col) or (not cabs and c == 0)


def referenced_column(item_rel, col):
    cabs, c, _rabs, _r = item_rel
    return c if cabs else col + c


def canonical_items(dom_items, col):
    """Kanonische Form: Bezüge auf andere Spalten = gleiche Zeile,
    Bezug auf die eigene Spalte = Zeile darüber (Übertragsformel)."""
    out = []
    for it in dom_items:
        if it[0] == "R" and it[2] is None:
            cabs, c, rabs, r = it[1]
            if not rabs:
                r = -1 if own_column(it[1], col) else 0
            out.append(("R", (cabs, c, rabs, r), None))
        else:
            out.append(it)
    return tuple(out)


def render_with_items(formula, row, col, new_items):
    """Formel neu schreiben: alle Bezug-Items (R/E) durch new_items ersetzen."""
    toks = list(tokenize(formula))
    items, positions = template(formula, row, col)
    if len(items) != len(new_items):
        raise ValueError("Schablone passt nicht")
    out = [t.value for t in toks]
    for it, new, pos in zip(items, new_items, positions):
        if pos is None:
            continue
        if new[0] == "E":
            out[pos] = "#REF!"
            continue
        if new[0] != "R":
            continue

        def absol(e):
            cabs, c, rabs, r = e
            return render_endpoint(cabs, c if cabs else col + c, rabs, r if rabs else row + r)

        a = absol(new[1])
        if a is None:
            out[pos] = "#REF!"
            continue
        if new[2] is not None:
            b = absol(new[2])
            out[pos] = a + ":" + (b if b else "#REF!")
        else:
            out[pos] = a
    s = "".join(out)
    return s[1:] if s.startswith("=") else s


def ref_rows(formula, row, col):
    """Liste der (Spalte, Zeilenabstand) aller einfachen relativen Bezüge."""
    items, _ = template(formula, row, col)
    res = []
    for it in items:
        if it[0] == "R" and it[2] is None and not it[1][2]:
            res.append((referenced_column(it[1], col), it[1][3]))
    return res


# --------------------------------------------------------------------------- Parser
class _Parser:
    def __init__(self, tokens):
        self.t = [x for x in tokens if x.type != Token.WSPACE]
        self.i = 0

    def peek(self):
        return self.t[self.i] if self.i < len(self.t) else None

    def take(self):
        x = self.peek()
        self.i += 1
        return x

    def parse(self):
        e = self.comparison()
        if self.peek() is not None:
            raise Unsupported("Restliche Tokens")
        return e

    def _binary(self, sub, ops):
        a = sub()
        while True:
            t = self.peek()
            if t is not None and t.type == Token.OP_IN and t.value in ops:
                self.take()
                a = ("bin", t.value, a, sub())
            else:
                return a

    def comparison(self):
        return self._binary(self.concat, ("=", "<>", "<", ">", "<=", ">="))

    def concat(self):
        return self._binary(self.additive, ("&",))

    def additive(self):
        return self._binary(self.mult, ("+", "-"))

    def mult(self):
        return self._binary(self.power, ("*", "/"))

    def power(self):
        return self._binary(self.unary, ("^",))

    def unary(self):
        t = self.peek()
        if t is not None and t.type == Token.OP_PRE:
            self.take()
            a = self.unary()
            return ("neg", a) if t.value == "-" else a
        a = self.primary()
        while True:
            t = self.peek()
            if t is not None and t.type == Token.OP_POST and t.value == "%":
                self.take()
                a = ("pct", a)
            else:
                return a

    def primary(self):
        t = self.take()
        if t is None:
            raise Unsupported("Formelende")
        if t.type == Token.OPERAND:
            st = t.subtype
            if st == Token.NUMBER:
                return ("const", float(t.value))
            if st == Token.TEXT:
                return ("const", t.value[1:-1].replace('""', '"'))
            if st == Token.LOGICAL:
                return ("const", t.value.upper() == "TRUE")
            if st == Token.ERROR:
                return ("const", ERRORS.get(t.value.upper(), XLError(t.value.upper())))
            if st == Token.RANGE:
                p = parse_ref(t.value)
                if p is None:
                    raise Unsupported("Name/Bezug " + t.value)
                sheet, e1, e2 = p
                if e2 is None:
                    return ("cell", sheet, e1[3], e1[1])
                return ("range", sheet, min(e1[3], e2[3]), min(e1[1], e2[1]), max(e1[3], e2[3]), max(e1[1], e2[1]))
            raise Unsupported("Operand")
        if t.type == Token.FUNC and t.subtype == Token.OPEN:
            name = t.value[:-1].upper()
            if name.startswith("_XLFN."):
                name = name[6:]
            args = []
            nxt = self.peek()
            if nxt is not None and nxt.type == Token.FUNC and nxt.subtype == Token.CLOSE:
                self.take()
                return ("func", name, args)
            while True:
                nxt = self.peek()
                if nxt is None:
                    raise Unsupported("Funktion offen")
                if (nxt.type == Token.SEP and nxt.subtype == Token.ARG) or (nxt.type == Token.FUNC and nxt.subtype == Token.CLOSE):
                    args.append(("missing",))
                else:
                    args.append(self.comparison())
                sep = self.take()
                if sep is None:
                    raise Unsupported("Funktion offen")
                if sep.type == Token.SEP and sep.subtype == Token.ARG:
                    continue
                if sep.type == Token.FUNC and sep.subtype == Token.CLOSE:
                    break
                raise Unsupported("Unerwartetes Token")
            return ("func", name, args)
        if t.type == Token.PAREN and t.subtype == Token.OPEN:
            e = self.comparison()
            c = self.take()
            if c is None or c.type != Token.PAREN:
                raise Unsupported("Klammer")
            return e
        raise Unsupported("Token " + repr(t.value))


@lru_cache(maxsize=20000)
def parse_formula(formula):
    return _Parser(tokenize(formula)).parse()


# --------------------------------------------------------------------------- Auswerter
class RangeVal:
    __slots__ = ("sheet", "r1", "c1", "r2", "c2")

    def __init__(self, sheet, r1, c1, r2, c2):
        self.sheet, self.r1, self.c1, self.r2, self.c2 = sheet, r1, c1, r2, c2


def _rank(v):
    if isinstance(v, bool):
        return 2
    if isinstance(v, str):
        return 1
    return 0


class Evaluator:
    """Berechnet Formeln auf einem CellSource-Objekt.

    source muss bieten:
      source.get(sheet, r, c) -> ("f", formel) | ("v", wert) | None
      source.has_sheet(name) -> bool
    """

    def __init__(self, source, overrides=None, index_cache=None, memo=None):
        self.src = source
        self.memo = {} if memo is None else memo
        self.overrides = {} if overrides is None else overrides
        self.index_cache = {} if index_cache is None else index_cache
        self.active = set()

    # ---- Zellen
    def cell(self, sheet, r, c):
        key = (sheet, r, c)
        if key in self.memo:
            return self.memo[key]
        raw = self.overrides.get(key) if self.overrides else None
        if raw is None:
            if not self.src.has_sheet(sheet):
                return REF
            raw = self.src.get(sheet, r, c)
        if raw is None:
            return EMPTY
        kind, x = raw
        if kind == "v":
            if x is None or (isinstance(x, str) and x == ""):
                return EMPTY
            if hasattr(x, "toordinal") and not isinstance(x, (int, float)):
                return x  # Datum: als Konstante behandeln
            return x
        if key in self.active:
            return VALUE
        self.active.add(key)
        try:
            v = self.formula(x, sheet, r, c)
        finally:
            self.active.discard(key)
        self.memo[key] = v
        return v

    def formula(self, text, sheet, r=None, c=None):
        try:
            ast = parse_formula(text)
        except Exception:
            return UNKNOWN
        try:
            v = self.ev(ast, sheet)
        except Unsupported:
            return UNKNOWN
        except RecursionError:
            return UNKNOWN
        if isinstance(v, RangeVal):
            if v.r1 == v.r2 and v.c1 == v.c2:
                v = self.cell(v.sheet, v.r1, v.c1)
            else:
                return VALUE
        return v

    # ---- Hilfen
    def _sheet(self, s, cur):
        return s if s is not None else cur

    def scalar(self, v):
        if isinstance(v, RangeVal):
            if v.r1 == v.r2 and v.c1 == v.c2:
                return self.cell(v.sheet, v.r1, v.c1)
            return VALUE
        return v

    def num(self, v):
        v = self.scalar(v)
        if isinstance(v, XLError):
            return v
        if v is EMPTY:
            return 0.0
        if v is UNKNOWN:
            raise Unsupported("unbekannter Wert")
        if isinstance(v, bool):
            return 1.0 if v else 0.0
        if isinstance(v, (int, float)):
            return float(v)
        if isinstance(v, str):
            try:
                return float(v.strip().replace(",", ".")) if v.strip() else VALUE
            except ValueError:
                return VALUE
        raise Unsupported("Typ")

    def text(self, v):
        v = self.scalar(v)
        if isinstance(v, XLError):
            return v
        if v is EMPTY:
            return ""
        if v is UNKNOWN:
            raise Unsupported("unbekannter Wert")
        if isinstance(v, bool):
            return "TRUE" if v else "FALSE"
        if isinstance(v, (int, float)):
            return fmt_num(v)
        if isinstance(v, str):
            return v
        raise Unsupported("Typ")

    def truth(self, v):
        v = self.scalar(v)
        if isinstance(v, XLError):
            return v
        if v is EMPTY:
            return False
        if v is UNKNOWN:
            raise Unsupported("unbekannter Wert")
        if isinstance(v, bool):
            return v
        if isinstance(v, (int, float)):
            return v != 0
        if isinstance(v, str):
            if v.upper() == "TRUE":
                return True
            if v.upper() == "FALSE":
                return False
            return VALUE
        raise Unsupported("Typ")

    def compare(self, a, b):
        a = self.scalar(a)
        b = self.scalar(b)
        for x in (a, b):
            if isinstance(x, XLError):
                return x
            if x is UNKNOWN:
                raise Unsupported("unbekannter Wert")
        if a is EMPTY:
            a = "" if isinstance(b, str) else (False if isinstance(b, bool) else 0.0)
        if b is EMPTY:
            b = "" if isinstance(a, str) else (False if isinstance(a, bool) else 0.0)
        if hasattr(a, "toordinal") and not isinstance(a, (int, float, str)):
            raise Unsupported("Datum")
        if hasattr(b, "toordinal") and not isinstance(b, (int, float, str)):
            raise Unsupported("Datum")
        ra, rb = _rank(a), _rank(b)
        if ra != rb:
            return -1 if ra < rb else 1
        if isinstance(a, str):
            a, b = a.casefold(), b.casefold()
        elif not isinstance(a, bool):
            a, b = float(a), float(b)
        return 0 if a == b else (-1 if a < b else 1)

    def iter_range(self, rv):
        for r in range(rv.r1, rv.r2 + 1):
            for c in range(rv.c1, rv.c2 + 1):
                yield self.cell(rv.sheet, r, c)

    # ---- Ausdrücke
    def ev(self, node, sheet):
        kind = node[0]
        if kind == "const":
            return node[1]
        if kind == "cell":
            return self.cell(self._sheet(node[1], sheet), node[2], node[3])
        if kind == "range":
            return RangeVal(self._sheet(node[1], sheet), node[2], node[3], node[4], node[5])
        if kind == "missing":
            return EMPTY
        if kind == "neg":
            n = self.num(self.ev(node[1], sheet))
            return n if isinstance(n, XLError) else -n
        if kind == "pct":
            n = self.num(self.ev(node[1], sheet))
            return n if isinstance(n, XLError) else n / 100.0
        if kind == "bin":
            op = node[1]
            a = self.ev(node[2], sheet)
            b = self.ev(node[3], sheet)
            if op in ("=", "<>", "<", ">", "<=", ">="):
                c = self.compare(a, b)
                if isinstance(c, XLError):
                    return c
                return {"=": c == 0, "<>": c != 0, "<": c < 0, ">": c > 0, "<=": c <= 0, ">=": c >= 0}[op]
            if op == "&":
                x, y = self.text(a), self.text(b)
                if isinstance(x, XLError):
                    return x
                if isinstance(y, XLError):
                    return y
                return x + y
            x, y = self.num(a), self.num(b)
            if isinstance(x, XLError):
                return x
            if isinstance(y, XLError):
                return y
            if op == "+":
                return x + y
            if op == "-":
                return x - y
            if op == "*":
                return x * y
            if op == "/":
                return DIV0 if y == 0 else x / y
            if op == "^":
                try:
                    return x ** y
                except Exception:
                    return NUM
            raise Unsupported(op)
        if kind == "func":
            fn = getattr(self, "f_" + node[1].replace(".", "_"), None)
            if fn is None:
                raise Unsupported("Funktion " + node[1])
            return fn(node[2], sheet)
        raise Unsupported(kind)

    # ---- Funktionen
    def f_IF(self, args, sheet):
        if not args:
            raise Unsupported("IF")
        c = self.truth(self.ev(args[0], sheet))
        if isinstance(c, XLError):
            return c
        if c:
            if len(args) < 2:
                return True
            v = self.ev(args[1], sheet)
            return 0.0 if v is EMPTY and args[1][0] == "missing" else self.scalar(v)
        if len(args) < 3:
            return False
        v = self.ev(args[2], sheet)
        return 0.0 if v is EMPTY and args[2][0] == "missing" else self.scalar(v)

    def f_IFERROR(self, args, sheet):
        v = self.scalar(self.ev(args[0], sheet))
        if isinstance(v, XLError):
            return self.scalar(self.ev(args[1], sheet)) if len(args) > 1 else EMPTY
        return v

    def f_IFNA(self, args, sheet):
        v = self.scalar(self.ev(args[0], sheet))
        if v == NA:
            return self.scalar(self.ev(args[1], sheet))
        return v

    def _lookup_index(self, rv):
        key = (rv.sheet, rv.r1, rv.c1, rv.r2)
        idx = self.index_cache.get(key)
        if idx is None:
            idx = {}
            for r in range(rv.r1, rv.r2 + 1):
                v = self.cell(rv.sheet, r, rv.c1)
                if v is EMPTY or isinstance(v, XLError) or v is UNKNOWN:
                    continue
                k = self._key(v)
                if k not in idx:
                    idx[k] = r
            self.index_cache[key] = idx
        return idx

    @staticmethod
    def _key(v):
        if isinstance(v, bool):
            return ("b", v)
        if isinstance(v, (int, float)):
            return ("n", float(v))
        if isinstance(v, str):
            return ("s", v.casefold())
        return ("o", str(v))

    def f_VLOOKUP(self, args, sheet):
        if len(args) < 3:
            raise Unsupported("VLOOKUP")
        x = self.scalar(self.ev(args[0], sheet))
        rv = self.ev(args[1], sheet)
        col = self.num(self.ev(args[2], sheet))
        exact = False
        if len(args) > 3:
            e = self.truth(self.ev(args[3], sheet))
            if isinstance(e, XLError):
                return e
            exact = not e
        if isinstance(x, XLError):
            return x
        if isinstance(col, XLError):
            return col
        if x is UNKNOWN:
            raise Unsupported("unbekannter Wert")
        if not isinstance(rv, RangeVal):
            return NA
        col = int(col)
        if col < 1:
            return VALUE
        if col > rv.c2 - rv.c1 + 1:
            return REF
        if x is EMPTY:
            return NA
        if exact:
            if isinstance(x, str) and any(ch in x for ch in "*?~"):
                pat = re.compile("^" + re.escape(x.casefold()).replace(r"\*", ".*").replace(r"\?", ".") + "$", re.S)
                hit = None
                for r in range(rv.r1, rv.r2 + 1):
                    v = self.cell(rv.sheet, r, rv.c1)
                    if isinstance(v, str) and pat.match(v.casefold()):
                        hit = r
                        break
            else:
                hit = self._lookup_index(rv).get(self._key(x))
            if hit is None:
                return NA
        else:
            hit = None
            for r in range(rv.r1, rv.r2 + 1):
                v = self.cell(rv.sheet, r, rv.c1)
                if v is EMPTY or isinstance(v, XLError):
                    continue
                if _rank(v) != _rank(x):
                    continue
                c = self.compare(v, x)
                if c <= 0:
                    hit = r
                else:
                    break
            if hit is None:
                return NA
        v = self.cell(rv.sheet, hit, rv.c1 + col - 1)
        return 0.0 if v is EMPTY else v

    def f_MATCH(self, args, sheet):
        x = self.scalar(self.ev(args[0], sheet))
        rv = self.ev(args[1], sheet)
        mode = self.num(self.ev(args[2], sheet)) if len(args) > 2 else 1.0
        if isinstance(x, XLError):
            return x
        if not isinstance(rv, RangeVal) or mode != 0:
            raise Unsupported("MATCH")
        i = 0
        for v in self.iter_range(rv):
            i += 1
            if v is not EMPTY and not isinstance(v, XLError) and _rank(v) == _rank(x) and self.compare(v, x) == 0:
                return float(i)
        return NA

    def f_INDEX(self, args, sheet):
        rv = self.ev(args[0], sheet)
        r = self.num(self.ev(args[1], sheet)) if len(args) > 1 else 1.0
        c = self.num(self.ev(args[2], sheet)) if len(args) > 2 else 1.0
        if isinstance(r, XLError):
            return r
        if isinstance(c, XLError):
            return c
        if not isinstance(rv, RangeVal):
            raise Unsupported("INDEX")
        if rv.r1 == rv.r2 and len(args) == 2:
            c, r = r, 1.0
        rr, cc = rv.r1 + int(r) - 1, rv.c1 + int(c) - 1
        if rr > rv.r2 or cc > rv.c2 or r < 1 or c < 1:
            return REF
        v = self.cell(rv.sheet, rr, cc)
        return 0.0 if v is EMPTY else v

    def f_LEN(self, args, sheet):
        s = self.text(self.ev(args[0], sheet))
        return s if isinstance(s, XLError) else float(len(s))

    def f_TRIM(self, args, sheet):
        s = self.text(self.ev(args[0], sheet))
        return s if isinstance(s, XLError) else re.sub(" +", " ", s).strip(" ")

    def f_UPPER(self, args, sheet):
        s = self.text(self.ev(args[0], sheet))
        return s if isinstance(s, XLError) else s.upper()

    def f_LOWER(self, args, sheet):
        s = self.text(self.ev(args[0], sheet))
        return s if isinstance(s, XLError) else s.lower()

    def f_LEFT(self, args, sheet):
        s = self.text(self.ev(args[0], sheet))
        n = self.num(self.ev(args[1], sheet)) if len(args) > 1 else 1.0
        if isinstance(s, XLError):
            return s
        if isinstance(n, XLError):
            return n
        return s[: int(n)]

    def f_RIGHT(self, args, sheet):
        s = self.text(self.ev(args[0], sheet))
        n = self.num(self.ev(args[1], sheet)) if len(args) > 1 else 1.0
        if isinstance(s, XLError):
            return s
        if isinstance(n, XLError):
            return n
        return s[-int(n):] if int(n) > 0 else ""

    def f_MID(self, args, sheet):
        s = self.text(self.ev(args[0], sheet))
        a = self.num(self.ev(args[1], sheet))
        n = self.num(self.ev(args[2], sheet))
        for x in (s, a, n):
            if isinstance(x, XLError):
                return x
        return s[int(a) - 1: int(a) - 1 + int(n)]

    def f_CONCATENATE(self, args, sheet):
        out = []
        for a in args:
            s = self.text(self.ev(a, sheet))
            if isinstance(s, XLError):
                return s
            out.append(s)
        return "".join(out)

    f_CONCAT = f_CONCATENATE

    def f_EXACT(self, args, sheet):
        a = self.text(self.ev(args[0], sheet))
        b = self.text(self.ev(args[1], sheet))
        if isinstance(a, XLError):
            return a
        if isinstance(b, XLError):
            return b
        return a == b

    def _numbers(self, args, sheet):
        for a in args:
            v = self.ev(a, sheet)
            if isinstance(v, RangeVal):
                for x in self.iter_range(v):
                    if isinstance(x, XLError):
                        yield x
                    elif x is UNKNOWN:
                        raise Unsupported("unbekannter Wert")
                    elif isinstance(x, (int, float)) and not isinstance(x, bool):
                        yield float(x)
            else:
                n = self.num(v)
                yield n

    def f_SUM(self, args, sheet):
        total = 0.0
        for n in self._numbers(args, sheet):
            if isinstance(n, XLError):
                return n
            total += n
        return total

    def f_MAX(self, args, sheet):
        vals = []
        for n in self._numbers(args, sheet):
            if isinstance(n, XLError):
                return n
            vals.append(n)
        return max(vals) if vals else 0.0

    def f_MIN(self, args, sheet):
        vals = []
        for n in self._numbers(args, sheet):
            if isinstance(n, XLError):
                return n
            vals.append(n)
        return min(vals) if vals else 0.0

    def f_COUNT(self, args, sheet):
        return float(sum(1 for n in self._numbers(args, sheet) if not isinstance(n, XLError)))

    def f_COUNTA(self, args, sheet):
        n = 0
        for a in args:
            v = self.ev(a, sheet)
            if isinstance(v, RangeVal):
                n += sum(1 for x in self.iter_range(v) if x is not EMPTY)
            elif v is not EMPTY:
                n += 1
        return float(n)

    def f_ROUND(self, args, sheet):
        x = self.num(self.ev(args[0], sheet))
        d = self.num(self.ev(args[1], sheet)) if len(args) > 1 else 0.0
        if isinstance(x, XLError):
            return x
        if isinstance(d, XLError):
            return d
        q = 10 ** int(d)
        return math.floor(abs(x) * q + 0.5) / q * (1 if x >= 0 else -1)

    def f_ABS(self, args, sheet):
        x = self.num(self.ev(args[0], sheet))
        return x if isinstance(x, XLError) else abs(x)

    def f_INT(self, args, sheet):
        x = self.num(self.ev(args[0], sheet))
        return x if isinstance(x, XLError) else float(math.floor(x))

    def f_VALUE(self, args, sheet):
        return self.num(self.ev(args[0], sheet))

    def f_AND(self, args, sheet):
        res = True
        for a in args:
            t = self.truth(self.ev(a, sheet))
            if isinstance(t, XLError):
                return t
            res = res and t
        return res

    def f_OR(self, args, sheet):
        res = False
        for a in args:
            t = self.truth(self.ev(a, sheet))
            if isinstance(t, XLError):
                return t
            res = res or t
        return res

    def f_NOT(self, args, sheet):
        t = self.truth(self.ev(args[0], sheet))
        return t if isinstance(t, XLError) else (not t)

    def f_ISBLANK(self, args, sheet):
        return self.scalar(self.ev(args[0], sheet)) is EMPTY

    def f_ISERROR(self, args, sheet):
        return isinstance(self.scalar(self.ev(args[0], sheet)), XLError)

    def f_ISNA(self, args, sheet):
        return self.scalar(self.ev(args[0], sheet)) == NA

    def f_ISNUMBER(self, args, sheet):
        v = self.scalar(self.ev(args[0], sheet))
        return isinstance(v, (int, float)) and not isinstance(v, bool)

    def f_ISTEXT(self, args, sheet):
        return isinstance(self.scalar(self.ev(args[0], sheet)), str)

    def f_TRUE(self, args, sheet):
        return True

    def f_FALSE(self, args, sheet):
        return False
