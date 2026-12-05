# -*- coding: utf-8 -*-
# SPDX-License-Identifier: GPL-3.0-or-later
"""Schreibt Zelländerungen direkt in das XML einer .xlsx-Datei.

Alles, was nicht geändert wird (Formatierung, Spaltenbreiten, Filter, bedingte
Formatierung, Datenüberprüfung, Google-/Excel-Zusatzdaten …), bleibt Byte für
Byte erhalten. Geänderte Formeln bekommen sofort ihr berechnetes Ergebnis;
zusätzlich wird Excel angewiesen, beim Öffnen alles neu zu berechnen.
"""
from __future__ import annotations

import html
import posixpath
import re
import zipfile

from openpyxl.formula.translate import Translator
from openpyxl.utils import column_index_from_string, get_column_letter

import fl_formula as F

ROW_RE = re.compile(r"<row\b([^>]*?)(/>|>(.*?)</row>)", re.S)
CELL_RE = re.compile(r"<c\b([^>]*?)(/>|>(.*?)</c>)", re.S)
REF_RE = re.compile(r'\br="([A-Z]+)(\d+)"')
ROWNUM_RE = re.compile(r'\br="(\d+)"')
S_RE = re.compile(r'\bs="(\d+)"')
T_RE = re.compile(r'\bt="([^"]*)"')
F_RE = re.compile(r"<f\b([^>]*?)(?:/>|>(.*?)</f>)", re.S)
V_RE = re.compile(r"<v\b[^>]*?(?:/>|>.*?</v>)", re.S)
ATTR_RE = re.compile(r'([\w:]+)="([^"]*)"')


def esc(s):
    return s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def unesc(s):
    return html.unescape(s)


def _attrs(tag_attr_text):
    return {k: unesc(v) for k, v in ATTR_RE.findall(tag_attr_text)}


def _num_txt(v):
    if isinstance(v, int):
        return str(v)
    if v.is_integer() and abs(v) < 1e15:
        return str(int(v))
    return repr(v)


def _result_xml(result):
    """-> (t-Attribut oder None, <v>-Element oder '')."""
    if result is None or result is F.UNKNOWN:
        return None, ""
    if isinstance(result, F.XLError):
        return "e", f"<v>{esc(result.code)}</v>"
    if isinstance(result, bool):
        return "b", f"<v>{1 if result else 0}</v>"
    if result is F.EMPTY:
        return None, "<v>0</v>"
    if isinstance(result, (int, float)):
        return None, f"<v>{_num_txt(float(result))}</v>"
    if isinstance(result, str):
        return "str", f"<v>{esc(result)}</v>"
    return None, ""


class _Cell:
    __slots__ = ("col", "attrs", "inner", "text", "dirty")

    def __init__(self, col, attrs, inner, text):
        self.col, self.attrs, self.inner, self.text, self.dirty = col, attrs, inner, text, False

    def style(self):
        m = S_RE.search(self.attrs)
        return m.group(1) if m else None

    def t(self):
        m = T_RE.search(self.attrs)
        return m.group(1) if m else None


class _Row:
    __slots__ = ("num", "attrs", "cells", "text", "dirty")

    def __init__(self, num, attrs, cells, text):
        self.num, self.attrs, self.cells, self.text, self.dirty = num, attrs, cells, text, False


def _parse_rows(body):
    rows = []
    for m in ROW_RE.finditer(body):
        attrs = m.group(1)
        num = int(ROWNUM_RE.search(attrs).group(1))
        cells = []
        for cm in CELL_RE.finditer(m.group(3) or ""):
            rm = REF_RE.search(cm.group(1))
            if not rm:
                continue
            cells.append(_Cell(column_index_from_string(rm.group(1)), cm.group(1), cm.group(3), cm.group(0)))
        rows.append(_Row(num, attrs, cells, m.group(0)))
    return rows


def _cell_ref(col, row):
    return f"{get_column_letter(col)}{row}"


def _build(ref, style, tattr, inner):
    s = f' s="{style}"' if style is not None else ""
    t = f' t="{tattr}"' if tattr else ""
    if inner:
        return f'<c r="{ref}"{s}{t}>{inner}</c>'
    return f'<c r="{ref}"{s}{t}/>'


def patch_sheet_xml(xml, edits, results, orig_index=None, marks=None, style_for=None):
    """edits: {(r,c): NewContent}, results: {(r,c): wert}, marks: {(r,c): Farbe} -> neues XML."""
    m1 = re.search(r"<sheetData\b[^>]*?(/>|>)", xml)
    if not m1:
        raise ValueError("sheetData nicht gefunden")
    if m1.group(1) == "/>":
        head, body, tail = xml[:m1.start()] + "<sheetData>", "", "</sheetData>" + xml[m1.end():]
    else:
        end = xml.index("</sheetData>", m1.end())
        head, body, tail = xml[:m1.end()], xml[m1.end():end], xml[end:]
    rows = _parse_rows(body)
    rowmap = {r.num: r for r in rows}
    cellmap = {}
    for r in rows:
        for c in r.cells:
            cellmap[(r.num, c.col)] = (r, c)

    # Original-Inhalte (für verschobene Werte) – vor jeder Änderung festhalten
    orig = {k: (c.attrs, c.inner) for k, (r, c) in cellmap.items()}

    # --- gemeinsame Formeln (shared) auflösen, wenn ein Mitglied geändert wird
    groups = {}
    for (rn, cn), (r, c) in cellmap.items():
        if c.inner and "<f" in c.inner:
            fm = F_RE.search(c.inner)
            if fm:
                fa = _attrs(fm.group(1))
                if fa.get("t") == "shared" and "si" in fa:
                    g = groups.setdefault(fa["si"], {"master": None, "members": []})
                    g["members"].append((rn, cn))
                    if fm.group(2) is not None and fa.get("ref"):
                        g["master"] = (rn, cn, unesc(fm.group(2)))
    touched_groups = set()
    member_of = {}
    for si, g in groups.items():
        for k in g["members"]:
            member_of[k] = si
    for k in edits:
        if k in member_of:
            touched_groups.add(member_of[k])
    for si in touched_groups:
        g = groups[si]
        if g["master"] is None:
            continue
        mr, mc, mtext = g["master"]
        tr = Translator("=" + mtext, origin=_cell_ref(mc, mr))
        for (rn, cn) in g["members"]:
            r, c = cellmap[(rn, cn)]
            explicit = tr.translate_formula(_cell_ref(cn, rn))[1:]
            c.inner = F_RE.sub(lambda _m: f"<f>{esc(explicit)}</f>", c.inner, count=1)
            c.dirty = True
            r.dirty = True

    # --- Änderungen anwenden
    def ensure_cell(rn, cn):
        r = rowmap.get(rn)
        if r is None:
            r = _Row(rn, f' r="{rn}"', [], "")
            rowmap[rn] = r
            rows.append(r)
            rows.sort(key=lambda x: x.num)
        for c in r.cells:
            if c.col == cn:
                return r, c
        # Stil von der Zelle darüber übernehmen
        style = None
        for up in range(rn - 1, 0, -1):
            if (up, cn) in cellmap:
                style = cellmap[(up, cn)][1].style()
                break
        attrs = f' r="{_cell_ref(cn, rn)}"' + (f' s="{style}"' if style else "")
        c = _Cell(cn, attrs, None, "")
        r.cells.append(c)
        r.cells.sort(key=lambda x: x.col)
        cellmap[(rn, cn)] = (r, c)
        return r, c

    for (rn, cn), new in edits.items():
        r, c = ensure_cell(rn, cn)
        ref = _cell_ref(cn, rn)
        style = c.style()
        if new.kind == "empty":
            c.text = _build(ref, style, None, "")
        elif new.kind == "formula":
            tattr, vxml = _result_xml(results.get((rn, cn)))
            c.text = _build(ref, style, tattr, f"<f>{esc(new.formula)}</f>{vxml}")
        else:
            src = new.src
            if src is not None and (src[1], src[2]) in orig:
                sattrs, sinner = orig[(src[1], src[2])]
                tm = T_RE.search(sattrs)
                inner = F_RE.sub("", sinner or "")
                c.text = _build(ref, style, tm.group(1) if tm else None, inner)
            else:
                v = new.value
                if isinstance(v, bool):
                    c.text = _build(ref, style, "b", f"<v>{1 if v else 0}</v>")
                elif isinstance(v, (int, float)):
                    c.text = _build(ref, style, None, f"<v>{_num_txt(float(v))}</v>")
                else:
                    sv = esc(F.display(v))
                    c.text = _build(ref, style, "inlineStr", f'<is><t xml:space="preserve">{sv}</t></is>')
        c.dirty = False  # Text ist fertig
        c.inner = None
        r.dirty = True

    # --- nur Ergebnisse aktualisieren (abhängige Formeln)
    for (rn, cn), val in results.items():
        if (rn, cn) in edits or (rn, cn) not in cellmap:
            continue
        r, c = cellmap[(rn, cn)]
        inner = c.inner or ""
        fm = F_RE.search(inner)
        if not fm:
            continue
        tattr, vxml = _result_xml(val)
        attrs = T_RE.sub("", c.attrs)
        if tattr:
            attrs += f' t="{tattr}"'
        c.attrs = attrs
        c.inner = fm.group(0) + vxml
        c.dirty = True
        r.dirty = True

    # --- farbige Markierung (Füllfarbe), Inhalt bleibt unverändert
    for (rn, cn), color in (marks or {}).items():
        r, c = ensure_cell(rn, cn)
        if (rn, cn) in edits:
            m = re.match(r"<c\b([^>]*?)(/?>)", c.text)
            attrs = m.group(1)
            sm = S_RE.search(attrs)
            new_s = style_for(int(sm.group(1)) if sm else 0, color)
            attrs = S_RE.sub("", attrs) + f' s="{new_s}"'
            c.text = f"<c{attrs}{m.group(2)}" + c.text[m.end():]
        else:
            sm = S_RE.search(c.attrs)
            new_s = style_for(int(sm.group(1)) if sm else 0, color)
            c.attrs = S_RE.sub("", c.attrs) + f' s="{new_s}"'
            c.dirty = True
        r.dirty = True

    # --- zusammensetzen
    out = []
    for r in rows:
        if not r.dirty:
            out.append(r.text)
            continue
        parts = []
        for c in r.cells:
            if c.dirty:
                if c.inner:
                    parts.append(f"<c{c.attrs}>{c.inner}</c>")
                else:
                    parts.append(f"<c{c.attrs}/>")
            else:
                parts.append(c.text)
        out.append(f"<row{r.attrs}>" + "".join(parts) + "</row>")
    return head + "".join(out) + tail


def sheet_parts(zf):
    """Blattname -> Pfad des Arbeitsblatt-XML im Zip."""
    wb = zf.read("xl/workbook.xml").decode("utf-8")
    rels = zf.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    relmap = {}
    for m in re.finditer(r"<Relationship\b([^>]*?)/?>", rels):
        a = _attrs(m.group(1))
        tgt = a.get("Target", "")
        if tgt.startswith("/"):
            path = tgt[1:]
        else:
            path = posixpath.normpath(posixpath.join("xl", tgt))
        relmap[a.get("Id")] = path
    out = {}
    for m in re.finditer(r"<sheet\b([^>]*?)/?>", wb):
        a = _attrs(m.group(1))
        rid = a.get("r:id") or next((v for k, v in a.items() if k.endswith(":id")), None)
        if a.get("name") and rid in relmap:
            out[a["name"]] = relmap[rid]
    return out


# --------------------------------------------------------------------------- bedingte Formatierung
WARN_DXF = ('<dxf><font><b/><color rgb="FF9C0006"/></font><fill><patternFill patternType="solid">'
            '<fgColor rgb="FFFFC7CE"/><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf>')
_CF_FORMULA_RE = re.compile(r"<formula>(.*?)</formula>", re.S)
_AFTER_CF = ("<dataValidations", "<hyperlinks", "<printOptions", "<pageMargins", "<pageSetup", "<headerFooter",
             "<rowBreaks", "<colBreaks", "<customProperties", "<cellWatches", "<ignoredErrors", "<smartTags",
             "<drawing", "<legacyDrawing", "<legacyDrawingHF", "<picture", "<oleObjects", "<controls",
             "<webPublishItems", "<tableParts", "<extLst", "</worksheet>")


def norm_cf(formula):
    return re.sub(r"\s+", "", formula).casefold()


def existing_cf_formulas(path):
    """Blattname -> Menge der vorhandenen Regel-Formeln (normalisiert)."""
    out = {}
    with zipfile.ZipFile(path) as z:
        for sheet, part in sheet_parts(z).items():
            xml = z.read(part).decode("utf-8")
            out[sheet] = {norm_cf(unesc(m.group(1))) for m in _CF_FORMULA_RE.finditer(xml)}
    return out


def add_dxf(styles_xml, dxf):
    """Fügt ein Differenzformat hinzu -> (neues XML, Index)."""
    m = re.search(r"<dxfs\b([^>]*?)/>", styles_xml)
    if m:
        return styles_xml[:m.start()] + f'<dxfs count="1">{dxf}</dxfs>' + styles_xml[m.end():], 0
    m = re.search(r"<dxfs\b([^>]*?)>(.*?)</dxfs>", styles_xml, re.S)
    if m:
        existing = re.findall(r"<dxf\b.*?</dxf>|<dxf/>", m.group(2), re.S)
        if dxf in existing:
            return styles_xml, existing.index(dxf)
        n = len(existing)
        attrs = re.sub(r'\s*count="\d+"', "", m.group(1))
        new = f'<dxfs{attrs} count="{n + 1}">{m.group(2)}{dxf}</dxfs>'
        return styles_xml[:m.start()] + new + styles_xml[m.end():], n
    # kein dxfs-Element: nach cellStyles (bzw. cellXfs) einfügen
    for anchor in ("</cellStyles>", "</cellXfs>"):
        i = styles_xml.find(anchor)
        if i >= 0:
            i += len(anchor)
            return styles_xml[:i] + f'<dxfs count="1">{dxf}</dxfs>' + styles_xml[i:], 0
    raise ValueError("styles.xml unbekannt aufgebaut")


def add_conditional_formats(xml, rules, dxf_id):
    present = {norm_cf(unesc(m.group(1))) for m in _CF_FORMULA_RE.finditer(xml)}
    prios = [int(p) for p in re.findall(r'<cfRule\b[^>]*\bpriority="(\d+)"', xml)]
    prio = max(prios) + 1 if prios else 1
    blocks = []
    for r in rules:
        if norm_cf(r["formula"]) in present:
            continue
        present.add(norm_cf(r["formula"]))
        blocks.append(f'<conditionalFormatting sqref="{r["sqref"]}"><cfRule type="expression" dxfId="{dxf_id}" '
                      f'priority="{prio}"><formula>{esc(r["formula"])}</formula></cfRule>'
                      f'</conditionalFormatting>')
        prio += 1
    if not blocks:
        return xml
    ins = "".join(blocks)
    last = xml.rfind("</conditionalFormatting>")
    if last >= 0:
        i = last + len("</conditionalFormatting>")
        return xml[:i] + ins + xml[i:]
    start = xml.index("</sheetData>") + len("</sheetData>")
    pos = len(xml)
    for tag in _AFTER_CF:
        j = xml.find(tag, start)
        if j >= 0:
            pos = min(pos, j)
    return xml[:pos] + ins + xml[pos:]


class StyleRegistry:
    """Legt Kopien vorhandener Zellformate mit anderer Füllfarbe an (für die Markierung)."""

    def __init__(self, styles_xml):
        self.xml = styles_xml
        m = re.search(r"<cellXfs\b[^>]*>(.*?)</cellXfs>", styles_xml, re.S)
        self.xfs = re.findall(r"<xf\b[^>]*?(?:/>|>.*?</xf>)", m.group(1), re.S)
        fm = re.search(r"<fills\b[^>]*>(.*?)</fills>", styles_xml, re.S)
        self.n_fills = len(re.findall(r"<fill\b.*?</fill>|<fill/>", fm.group(1), re.S))
        self.new_fills, self.new_xfs, self.fill_ids, self.cache = [], [], {}, {}

    def style_for(self, s, color):
        key = (s, color)
        if key not in self.cache:
            if color not in self.fill_ids:
                self.fill_ids[color] = self.n_fills + len(self.new_fills)
                self.new_fills.append(f'<fill><patternFill patternType="solid"><fgColor rgb="FF{color}"/>'
                                      f'<bgColor rgb="FF{color}"/></patternFill></fill>')
            base = self.xfs[s] if s < len(self.xfs) else self.xfs[0]
            head = re.match(r"<xf\b[^>]*?(?=/?>)", base).group(0)
            rest = base[len(head):]
            head = re.sub(r'\s(fillId|applyFill)="[^"]*"', "", head)
            head += f' fillId="{self.fill_ids[color]}" applyFill="1"'
            self.cache[key] = len(self.xfs) + len(self.new_xfs)
            self.new_xfs.append(head + rest)
        return self.cache[key]

    def result(self):
        xml = self.xml
        if self.new_fills:
            def extend(tag, extra, total):
                def sub(m):
                    attrs = re.sub(r'\s*count="\d+"', "", m.group(1))
                    return f'<{tag} count="{total}"{attrs}>{m.group(2)}{"".join(extra)}</{tag}>'
                return sub

            xml = re.sub(r"<fills\b([^>]*)>(.*?)</fills>",
                         extend("fills", self.new_fills, self.n_fills + len(self.new_fills)), xml, count=1, flags=re.S)
            xml = re.sub(r"<cellXfs\b([^>]*)>(.*?)</cellXfs>",
                         extend("cellXfs", self.new_xfs, len(self.xfs) + len(self.new_xfs)), xml, count=1, flags=re.S)
        return xml


def write_patched(src_path, dst_path, book, edits, results, features=None, marks=None):
    """edits: {(blatt,r,c): NewContent}; results: {(blatt,r,c): wert}; features: Regeln;
    marks: {(blatt,r,c): Farbe (RRGGBB)} – Zellen farbig markieren, ohne den Inhalt zu ändern."""
    by_sheet = {}
    for (s, r, c), v in edits.items():
        by_sheet.setdefault(s, ({}, {}))[0][(r, c)] = v
    for (s, r, c), v in results.items():
        by_sheet.setdefault(s, ({}, {}))[1][(r, c)] = v
    marks_by_sheet = {}
    for (s, r, c), color in (marks or {}).items():
        marks_by_sheet.setdefault(s, {})[(r, c)] = color
    feats_by_sheet = {}
    for f in features or []:
        feats_by_sheet.setdefault(f["sheet"], []).append(f)
    with zipfile.ZipFile(src_path) as zin:
        parts = sheet_parts(zin)
        replaced = {}
        dxf_id = None
        reg = StyleRegistry(zin.read("xl/styles.xml").decode("utf-8")) if marks_by_sheet else None
        for sheet in set(by_sheet) | set(feats_by_sheet) | set(marks_by_sheet):
            part = parts[sheet]
            xml = zin.read(part).decode("utf-8")
            if sheet in by_sheet or sheet in marks_by_sheet:
                ed, res = by_sheet.get(sheet, ({}, {}))
                xml = patch_sheet_xml(xml, ed, res, marks=marks_by_sheet.get(sheet),
                                      style_for=reg.style_for if reg else None)
            replaced[part] = xml.encode("utf-8")
        if reg is not None or feats_by_sheet:
            styles = reg.result() if reg is not None else zin.read("xl/styles.xml").decode("utf-8")
            if feats_by_sheet:
                styles, dxf_id = add_dxf(styles, WARN_DXF)
                for sheet in feats_by_sheet:  # dxf-Nummer erst jetzt bekannt
                    part = parts[sheet]
                    replaced[part] = add_conditional_formats(
                        replaced[part].decode("utf-8").replace('dxfId="__DXF__"', ""), feats_by_sheet[sheet],
                        dxf_id).encode("utf-8")
            replaced["xl/styles.xml"] = styles.encode("utf-8")
        # Excel soll beim Öffnen vollständig neu berechnen
        wb = zin.read("xl/workbook.xml").decode("utf-8")
        if re.search(r"<calcPr\b", wb):
            def fix(m):
                a = m.group(1)
                a = re.sub(r'\s*fullCalcOnLoad="[^"]*"', "", a)
                return f'<calcPr{a} fullCalcOnLoad="1"' + m.group(2)
            wb2 = re.sub(r"<calcPr\b([^>]*?)(/>|>)", fix, wb, count=1)
        else:
            wb2 = re.sub(r"(</sheets>(?:\s*<definedNames\b.*?</definedNames>|\s*<definedNames/>)?)",
                         r'\1<calcPr fullCalcOnLoad="1"/>', wb, count=1, flags=re.S)
        replaced["xl/workbook.xml"] = wb2.encode("utf-8")
        # veraltete Berechnungskette entfernen
        drop = set()
        names = zin.namelist()
        if "xl/calcChain.xml" in names:
            drop.add("xl/calcChain.xml")
            ct = zin.read("[Content_Types].xml").decode("utf-8")
            replaced["[Content_Types].xml"] = re.sub(r'<Override[^>]*PartName="/xl/calcChain.xml"[^>]*/>', "", ct).encode("utf-8")
            rels = zin.read("xl/_rels/workbook.xml.rels").decode("utf-8")
            replaced["xl/_rels/workbook.xml.rels"] = re.sub(r'<Relationship[^>]*Target="[^"]*calcChain.xml"[^>]*/>', "", rels).encode("utf-8")
        with zipfile.ZipFile(dst_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                if info.filename in drop:
                    continue
                data = replaced.get(info.filename)
                if data is None:
                    data = zin.read(info.filename)
                zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                zi.compress_type = zipfile.ZIP_DEFLATED
                zi.external_attr = info.external_attr
                zout.writestr(zi, data)
