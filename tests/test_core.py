# SPDX-License-Identifier: GPL-3.0-or-later
"""Tests mit der fiktiven Beispiel-Fundliste (beispiele/Beispiel_Fundliste_fiktiv.xlsx)."""
import os
import sys

import openpyxl
import pytest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
import fl_core as C  # noqa: E402

BSP = os.path.join(ROOT, "beispiele", "Beispiel_Fundliste_fiktiv.xlsx")


@pytest.fixture(scope="module")
def analysis():
    return C.analyze(BSP)


def test_verrutschte_spalte_erkannt(analysis):
    assert any("Spalte K (Material)" in n and "35" in n for n in analysis.notes)
    cats = analysis.by_category()
    assert len(cats["bezug"]) >= 25
    assert cats["summe"] and cats["fremdformel"] and cats["fehlend"] and cats["konflikt"]


def test_reparatur_ist_vollstaendig(analysis, tmp_path):
    out = tmp_path / "rep.xlsx"
    edits, _, proto = C.apply_and_save(analysis, str(out))
    assert edits and os.path.exists(proto)
    again = C.analyze(str(out))
    fixes = [i for i in again.items if C.CATEGORIES[i.cat][2] == "fix"]
    assert not fixes, [i.summary for i in fixes]
    ws = openpyxl.load_workbook(out)["Fundliste"]
    assert "J40" in ws["K40"].value          # Material bezieht sich wieder auf die eigene Zeile


def test_nur_markieren_aendert_keinen_inhalt(analysis, tmp_path):
    out = tmp_path / "mark.xlsx"
    edits, _, _ = C.apply_and_save(analysis, str(out), repair=False, mark=True)
    assert edits == {}
    before = openpyxl.load_workbook(BSP)["Fundliste"]
    after = openpyxl.load_workbook(out)["Fundliste"]
    for row in before.iter_rows():
        for cell in row:
            assert after[cell.coordinate].value == cell.value
    assert after["K40"].fill.fgColor.rgb.endswith(C.MARK_ERROR)


def test_reparieren_und_markieren(analysis, tmp_path):
    out = tmp_path / "beides.xlsx"
    C.apply_and_save(analysis, str(out), repair=True, mark=True)
    ws = openpyxl.load_workbook(out)["Fundliste"]
    assert ws["K40"].fill.fgColor.rgb.endswith(C.MARK_REPAIRED)
