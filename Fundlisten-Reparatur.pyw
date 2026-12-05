# -*- coding: utf-8 -*-
# SPDX-License-Identifier: GPL-3.0-or-later
"""Fundlisten-Reparatur – grafische Oberfläche (das eigentliche Programm).

Start: Doppelklick auf start.bat (Windows) bzw. start.command (macOS), auf diese Datei
oder auf die fertige .exe/.app – oder eine .xlsx-Datei darauf ziehen.

© 2026 Peter Meurer · Freie Software unter der GNU General Public License, Version 3
oder später (GPL-3.0-or-later). Keine Gewährleistung – Nutzung auf eigene Verantwortung.
"""
from __future__ import annotations

import datetime
import os
import queue
import shutil
import sys
import tempfile
import threading
import subprocess
import traceback
import webbrowser
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import fl_core as C  # noqa: E402
import fl_formula as F  # noqa: E402
import fl_theme as T  # noqa: E402
from openpyxl.utils import get_column_letter  # noqa: E402

APP = "Fundlisten-Reparatur"
VERSION = "1.2.1"
AUTHOR = "Peter Meurer"
COPYRIGHT = f"© 2026 {AUTHOR}"
LICENSE_NAME = "GPL-3.0-or-later"
PAYPAL_URL = "https://paypal.me/PeMeurer"
REPO_URL = "https://github.com/pemeurer/FundlistenReparatur"
LICENSE_TEXT = f"""{APP} {VERSION}
{COPYRIGHT}

Dieses Programm ist freie Software: Sie können es unter den Bedingungen der GNU General
Public License, wie von der Free Software Foundation veröffentlicht, weitergeben und/oder
verändern, entweder gemäß Version 3 der Lizenz oder (nach Ihrer Wahl) jeder späteren Version.

HAFTUNGSAUSSCHLUSS
Dieses Programm wird in der Hoffnung bereitgestellt, dass es nützlich ist, aber OHNE JEDE
GEWÄHRLEISTUNG – sogar ohne die implizite Gewährleistung der MARKTFÄHIGKEIT oder der EIGNUNG
FÜR EINEN BESTIMMTEN ZWECK. Die Nutzung erfolgt auf eigene Verantwortung. Der Autor übernimmt
keine Haftung für Schäden, Datenverluste, fehlerhafte Reparaturen oder Fehlinterpretationen der
Ergebnisse, soweit gesetzlich zulässig. Die automatische Analyse kann irren: Ergebnisse bitte vor
der Weiterverwendung prüfen (Protokoll-CSV) und Originaldateien gesondert sichern.

Den vollständigen Lizenztext finden Sie in der Datei LICENSE oder unter
https://www.gnu.org/licenses/gpl-3.0.html

Quelltext: {REPO_URL}

Die Originaldatei wird nie verändert – gespeichert wird immer als neue Datei.

Unterstützung und Weiterentwicklung sind willkommen:
{PAYPAL_URL}"""


def open_path(path):
    """Ordner/Datei mit dem Standardprogramm öffnen (Windows, macOS, Linux)."""
    try:
        if sys.platform == "win32":
            os.startfile(path)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
    except Exception:
        pass
KINDS = ("fix", "feature", "decide", "optional", "info")


class App(tk.Tk):
    def __init__(self, initial=None):
        super().__init__()
        self.title(APP)
        self.geometry("1380x820")
        self.minsize(1000, 600)
        self.analysis = None
        self.path = None
        self.q = queue.Queue()
        self.busy = False
        self.item_by_iid = {}
        self.cat_iids = {}
        self.settings = T.load_settings()
        mode = self.settings.get("theme")
        self.mode = mode if isinstance(mode, str) and mode in T.PALETTES else (
            "dark" if T.system_prefers_dark() else "light")
        self._setup_style()
        self._build()
        self.apply_theme(self.mode, save=False)
        self.after(60, lambda: T.set_titlebar_dark(self, self.mode == "dark"))
        self.after(100, self._poll)
        if initial:
            self.after(300, lambda: self.open_file(initial))

    # ------------------------------------------------------------------ Aussehen
    def _setup_style(self):
        self.style = st = ttk.Style(self)
        st.theme_use("clam")
        self.option_add("*Font", T.BASE_FONT)
        f = max(1.0, self.winfo_fpixels("1i") / 96.0)
        self.scale = f
        self.chk_size = int(round(18 * f))          # Häkchen-Kästchen im Baum
        self.big_size = int(round(20 * f))          # Häkchen „Diese Reparatur anwenden“
        self.radio_size = int(round(17 * f))
        self.pm_size = int(round(13 * f)) | 1       # Plus/Minus-Kästchen (ungerade = scharfe Linie)
        self.rowheight = int(round(28 * f))
        self.pm_w = self.pm_size + int(round(9 * f))  # Plus/Minus-Kästchen + Abstand
        mk = lambda w, h: tk.PhotoImage(master=self, width=w, height=h)
        self.img = {k: mk(self.chk_size, self.chk_size) for k in ("on", "off", "mix", "info")}
        self.img.update({k: mk(self.big_size, self.big_size) for k in ("big_on", "big_off")})
        self.img.update({k: mk(self.radio_size, self.radio_size) for k in ("radio_on", "radio_off")})
        # Kategoriezeilen: Plus/Minus-Kästchen und Häkchen-Kästchen in einem Bild.
        # (Tk 8.6 meldet „aufgeklappt“ nicht an eigene Aufklapp-Symbole weiter, daher
        # wird das Bild beim Auf-/Zuklappen selbst ausgetauscht.)
        for pm in ("plus", "minus"):
            for chk in ("on", "off", "mix", "info"):
                self.img[f"cat_{pm}_{chk}"] = mk(self.pm_w + self.chk_size, self.chk_size)
        # Eingebautes Aufklapp-Dreieck ausblenden (1 Pixel, durchsichtig)
        self.img["none"] = mk(1, 1)
        self.img["none"].transparency_set(0, 0, True)
        st.element_create("Treeitem.noindicator", "image", self.img["none"], sticky="w")
        st.layout("Treeview.Item", [("Treeitem.padding", {"sticky": "nswe", "children": [
            ("Treeitem.noindicator", {"side": "left", "sticky": ""}),
            ("Treeitem.image", {"side": "left", "sticky": ""}),
            ("Treeitem.focus", {"side": "left", "sticky": "", "children": [
                ("Treeitem.text", {"side": "left", "sticky": ""})]})]})])

    def apply_theme(self, mode, save=True):
        self.mode = mode
        pal = self.pal = T.PALETTES[mode]
        for k in ("on", "off", "mix", "info"):
            T.paint_checkbox(self.img[k], self.chk_size, k, pal)
        T.paint_checkbox(self.img["big_on"], self.big_size, "on", pal, bg_key="card")
        T.paint_checkbox(self.img["big_off"], self.big_size, "off", pal, bg_key="card")
        T.paint_radio(self.img["radio_on"], self.radio_size, True, pal)
        T.paint_radio(self.img["radio_off"], self.radio_size, False, pal)
        for pm in ("plus", "minus"):
            for chk in ("on", "off", "mix", "info"):
                T.paint_combo(self.img[f"cat_{pm}_{chk}"], pm, chk, pal, self.pm_w, self.pm_size, self.chk_size)
        T.apply_ttk(self.style, pal, self.rowheight)
        # Unterpunkte genau unter das Häkchen der Kategorie einrücken
        self.style.configure("Treeview", indent=self.pm_w)
        self.configure(bg=pal["bg"])
        self.lbl_title.configure(bg=pal["bg"], fg=pal["title"])
        for txt, bg, fg in ((self.summary, pal["summary"], pal["summary_fg"]), (self.d_text, pal["card"], pal["fg"])):
            txt.configure(bg=bg, fg=fg, insertbackground=fg, selectbackground=pal["sel"],
                          selectforeground=pal["sel_fg"], highlightthickness=0)
        self.summary.tag_configure("ok", foreground=pal["ok"])
        self._style_toggle(self.chk_apply)
        self.tree.tag_configure("off", foreground=pal["off"])
        for kind in KINDS:
            self.tree.tag_configure("k_" + kind, foreground=pal["kind_" + kind])
        self.rowtree.tag_configure("chg", background=pal["chg"])
        self.btn_theme.configure(text="☀  Hell" if mode == "dark" else "🌙  Dunkel")
        self.btn_paypal.configure(bg=pal["paypal_bg"], fg=pal["paypal_fg"], activebackground=pal["accent"],
                                  activeforeground="#ffffff")
        T.set_titlebar_dark(self, mode == "dark")
        if save:
            self.settings["theme"] = mode
            T.save_settings(self.settings)
            self.show_detail()

    def toggle_theme(self):
        self.apply_theme("light" if self.mode == "dark" else "dark")

    def _style_toggle(self, w):
        """Farben für tk.Checkbutton/tk.Radiobutton mit eigenen Kästchen."""
        pal = self.pal
        w.configure(bg=pal["card"], fg=pal["fg"], activebackground=pal["card"], activeforeground=pal["fg"],
                    selectcolor=pal["card"], disabledforeground=pal["disabled"], highlightthickness=0, bd=0,
                    relief="flat", offrelief="flat", overrelief="flat", cursor="hand2")

    # ------------------------------------------------------------------ Aufbau
    def _build(self):
        top = ttk.Frame(self, padding=(14, 10, 14, 6))
        top.pack(fill="x")
        self.lbl_title = tk.Label(top, text=APP, font=(T.FAMILY, 16, "bold"))
        self.lbl_title.pack(side="left")
        ttk.Label(top, text="  Formeln, verrutschte Spalten und Unstimmigkeiten in Fundlisten reparieren",
                  style="Sub.TLabel").pack(side="left", pady=(6, 0))

        bar = ttk.Frame(self, padding=(14, 0, 14, 8))
        bar.pack(fill="x")
        self.btn_open = ttk.Button(bar, text="📂  Fundliste öffnen …", style="Big.TButton", command=self.choose_file)
        self.btn_open.pack(side="left")
        self.btn_save = ttk.Button(bar, text="💾  Speichern / Exportieren …", style="Accent.TButton",
                                   command=self.save, state="disabled")
        self.btn_save.pack(side="left", padx=(8, 0))
        self.btn_defaults = ttk.Button(bar, text="Empfohlene Auswahl", command=self.reset_defaults, state="disabled")
        self.btn_defaults.pack(side="left", padx=(16, 0))
        self.btn_none = ttk.Button(bar, text="Alles abwählen", command=self.select_none, state="disabled")
        self.btn_none.pack(side="left", padx=(6, 0))
        self.btn_paypal = tk.Button(bar, text="☕ Unterstützen", relief="flat", bd=0, padx=10, pady=5,
                                    cursor="hand2", command=lambda: webbrowser.open(PAYPAL_URL),
                                    font=(T.FAMILY, 9, "bold"))
        self.btn_paypal.pack(side="right", padx=(6, 0))
        self.btn_info = ttk.Button(bar, text="ℹ Info & Lizenz", command=self.show_info)
        self.btn_info.pack(side="right", padx=(6, 0))
        self.btn_theme = ttk.Button(bar, text="🌙  Dunkel", command=self.toggle_theme, width=10)
        self.btn_theme.pack(side="right")
        self.lbl_file = ttk.Label(bar, text="Keine Datei geöffnet", style="Sub.TLabel")
        self.lbl_file.pack(side="left", padx=(16, 0))

        # Befund-Kasten
        self.summary = tk.Text(self, height=4, wrap="word", relief="flat", padx=12, pady=8,
                               font=(T.FAMILY, 10), cursor="arrow")
        self.summary.pack(fill="x", padx=14)
        self.summary.tag_configure("b", font=(T.FAMILY, 10, "bold"))
        self.summary.tag_configure("ok", font=(T.FAMILY, 10, "bold"))
        self._set_summary([("Öffnen Sie eine Fundliste (.xlsx). Die Datei wird nur gelesen – gespeichert wird "
                            "immer als neue Datei, das Original bleibt unverändert.", "")])
        self.summary.configure(state="disabled")

        # Filter
        flt = ttk.Frame(self, padding=(14, 8, 14, 4))
        flt.pack(fill="x")
        ttk.Label(flt, text="Suchen:").pack(side="left")
        self.var_filter = tk.StringVar()
        ent = ttk.Entry(flt, textvariable=self.var_filter, width=40)
        ent.pack(side="left", padx=(6, 0))
        ent.bind("<Return>", lambda e: self.refresh_tree())
        self.var_filter.trace_add("write", lambda *a: self._schedule_filter())
        ttk.Label(flt, text="  z. B. Stellennummer „370“, Kürzel „iwws“ oder Zelle „K3613“",
                  style="Sub.TLabel").pack(side="left")
        self.lbl_count = ttk.Label(flt, text="", style="Sub.TLabel")
        self.lbl_count.pack(side="right")

        # Hauptbereich
        pw = ttk.PanedWindow(self, orient="horizontal")
        pw.pack(fill="both", expand=True, padx=14, pady=(0, 6))
        left = ttk.Frame(pw)
        right = ttk.Frame(pw, style="Card.TFrame", padding=12)
        pw.add(left, weight=5)
        pw.add(right, weight=3)

        cols = ("zelle", "ort", "vorher", "nachher")
        self.tree = ttk.Treeview(left, columns=cols, selectmode="extended")
        self.tree.heading("#0", text="  Reparatur / Kategorie", anchor="w")
        self.tree.heading("zelle", text="Zelle", anchor="w")
        self.tree.heading("ort", text="Stelle / Pos. / Kürzel", anchor="w")
        self.tree.heading("vorher", text="Vorher", anchor="w")
        self.tree.heading("nachher", text="Nachher", anchor="w")
        self.tree.column("#0", width=340, stretch=False)
        self.tree.column("zelle", width=70, stretch=False)
        self.tree.column("ort", width=130, stretch=False)
        self.tree.column("vorher", width=190)
        self.tree.column("nachher", width=190)
        ys = ttk.Scrollbar(left, orient="vertical", command=self.tree.yview)
        xs = ttk.Scrollbar(left, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        ys.grid(row=0, column=1, sticky="ns")
        xs.grid(row=1, column=0, sticky="ew")
        left.rowconfigure(0, weight=1)
        left.columnconfigure(0, weight=1)
        self.tree.tag_configure("cat", font=(T.FAMILY, 10, "bold"))
        # Auf-/Zuklappen per Doppelklick oder Pfeiltaste: Plus/Minus-Bild nachziehen
        self.tree.bind("<<TreeviewOpen>>", lambda e: self.after_idle(self._sync_open_images))
        self.tree.bind("<<TreeviewClose>>", lambda e: self.after_idle(self._sync_open_images))
        self.tree.bind("<<TreeviewSelect>>", lambda e: self.show_detail())
        self.tree.bind("<Button-1>", self._on_click, add=True)
        self.tree.bind("<space>", lambda e: (self.toggle_selected(), "break")[1])

        # Detailbereich
        self.d_title = ttk.Label(right, text="Details", style="CardTitle.TLabel", wraplength=430, justify="left",
                                 font=(T.FAMILY, 12, "bold"))
        self.d_title.pack(anchor="w")
        self.d_sub = ttk.Label(right, text="Wählen Sie links einen Eintrag aus.", style="CardSub.TLabel",
                               wraplength=430, justify="left")
        self.d_sub.pack(anchor="w", pady=(2, 8))
        dtf = ttk.Frame(right, style="Card.TFrame")
        dtf.pack(fill="x")
        self.d_text = tk.Text(dtf, height=6, width=1, wrap="word", relief="flat", font=(T.FAMILY, 10),
                              padx=0, pady=0, cursor="arrow")
        dts = ttk.Scrollbar(dtf, orient="vertical", command=self.d_text.yview)
        self.d_text.configure(yscrollcommand=dts.set)
        dts.pack(side="right", fill="y")          # zuerst packen, sonst bekommt sie keinen Platz
        self.d_text.pack(side="left", fill="x", expand=True)
        self.d_text.configure(state="disabled")
        self.var_apply = tk.BooleanVar(value=False)
        self.chk_apply = tk.Checkbutton(right, text="  Diese Reparatur anwenden", variable=self.var_apply,
                                        command=self._apply_changed, indicatoron=False, compound="left",
                                        image=self.img["big_off"], selectimage=self.img["big_on"],
                                        font=(T.FAMILY, 10, "bold"), anchor="w", padx=0, pady=2)
        self.chk_apply.pack(anchor="w", pady=(8, 2))
        self.opt_frame = ttk.Frame(right, style="Card.TFrame")
        self.opt_frame.pack(fill="x", pady=(0, 8))
        self.var_opt = tk.IntVar(value=0)
        ttk.Label(right, text="Zeile im Überblick", style="CardTitle.TLabel",
                  font=(T.FAMILY, 12, "bold")).pack(anchor="w", pady=(6, 2))
        rowf = ttk.Frame(right, style="Card.TFrame")
        rowf.pack(fill="both", expand=True)
        self.rowtree = ttk.Treeview(rowf, columns=("jetzt", "neu"), show="tree headings", height=10,
                                    style="Row.Treeview")
        self.rowtree.heading("#0", text="Spalte", anchor="w")
        self.rowtree.heading("jetzt", text="Aktuell", anchor="w")
        self.rowtree.heading("neu", text="Nach Reparatur", anchor="w")
        self.rowtree.column("#0", width=140, stretch=False)
        self.rowtree.column("jetzt", width=150)
        self.rowtree.column("neu", width=150)
        self.rowtree.tag_configure("chg", font=(T.FAMILY, 10, "bold"))
        rys = ttk.Scrollbar(rowf, orient="vertical", command=self.rowtree.yview)
        self.rowtree.configure(yscrollcommand=rys.set)
        self.rowtree.pack(side="left", fill="both", expand=True)
        rys.pack(side="right", fill="y")

        # Statuszeile
        sb = ttk.Frame(self, padding=(14, 2, 14, 8))
        sb.pack(fill="x")
        self.prog = ttk.Progressbar(sb, mode="indeterminate", length=180)
        self.lbl_status = ttk.Label(sb, text="Bereit.", style="Sub.TLabel")
        self.lbl_status.pack(side="left")
        ttk.Label(sb, text=f"{COPYRIGHT} · Freie Software ({LICENSE_NAME}) · Keine Gewährleistung · v{VERSION}",
                  style="Sub.TLabel").pack(side="right", padx=(0, 12))
        self._filter_job = None

    # ------------------------------------------------------------------ Hilfen
    def _set_summary(self, parts):
        self.summary.configure(state="normal")
        self.summary.delete("1.0", "end")
        for text, tag in parts:
            self.summary.insert("end", text, tag)
        self.summary.configure(state="disabled")
        lines = int(self.summary.index("end-1c").split(".")[0])
        self.summary.configure(height=min(max(lines, 2), 8))

    def status(self, msg):
        self.lbl_status.configure(text=msg)

    def set_busy(self, busy, msg=""):
        self.busy = busy
        state = "disabled" if busy else "normal"
        self.btn_open.configure(state=state)
        has = self.analysis is not None and not busy
        for b in (self.btn_save, self.btn_defaults, self.btn_none):
            b.configure(state="normal" if has else "disabled")
        if busy:
            self.prog.pack(side="right")
            self.prog.start(12)
            self.config(cursor="watch")
        else:
            self.prog.stop()
            self.prog.pack_forget()
            self.config(cursor="")
        if msg:
            self.status(msg)

    def _poll(self):
        try:
            while True:
                kind, payload = self.q.get_nowait()
                if kind == "status":
                    self.status(payload)
                elif kind == "done":
                    payload()
                elif kind == "error":
                    self.set_busy(False, "Fehler.")
                    messagebox.showerror(APP, payload)
        except queue.Empty:
            pass
        self.after(100, self._poll)

    def run_bg(self, work, done, start_msg):
        self.set_busy(True, start_msg)

        def runner():
            try:
                res = work(lambda m: self.q.put(("status", m)))
                self.q.put(("done", lambda: done(res)))
            except PermissionError as e:
                self.q.put(("error", "Die Datei kann nicht geschrieben werden – ist sie noch in Excel geöffnet?\n\n" + str(e)))
            except Exception:
                self.q.put(("error", "Unerwarteter Fehler:\n\n" + traceback.format_exc()))

        threading.Thread(target=runner, daemon=True).start()

    # ------------------------------------------------------------------ Öffnen / Analysieren
    def choose_file(self):
        p = filedialog.askopenfilename(title="Fundliste öffnen",
                                       filetypes=[("Excel-Arbeitsmappe", "*.xlsx"), ("Alle Dateien", "*.*")])
        if p:
            self.open_file(p)

    def open_file(self, path):
        if not os.path.isfile(path):
            messagebox.showerror(APP, f"Datei nicht gefunden:\n{path}")
            return
        if not path.lower().endswith(".xlsx"):
            messagebox.showwarning(APP, "Bitte eine Excel-Datei im Format .xlsx wählen.\n"
                                        "(Google Tabellen: Datei → Herunterladen → Microsoft Excel)")
            return
        self.path = path
        self.analysis = None
        self.lbl_file.configure(text=path)
        self.tree.delete(*self.tree.get_children())
        self.item_by_iid.clear()
        self.cat_iids.clear()
        self.show_detail()  # Detailbereich der alten Datei leeren
        self._set_summary([("Analysiere … ", "b"), (os.path.basename(path), "")])
        self.run_bg(lambda say: C.analyze(path, progress=say), self._analysis_done, "Lese Datei …")

    def _analysis_done(self, analysis):
        self.analysis = analysis
        self.set_busy(False, "Analyse abgeschlossen.")
        self.refresh_tree()
        self._update_summary()
        first = next(iter(self.tree.get_children()), None)
        if first:
            self.tree.selection_set(first)
            self.tree.focus(first)

    def _update_summary(self):
        a = self.analysis
        parts = []
        fixes = [i for i in a.items if C.CATEGORIES[i.cat][2] == "fix"]
        decide = [i for i in a.items if i.cat == "konflikt"]
        if not fixes and not a.notes:
            parts.append(("✔ Keine defekten Formeln gefunden. ", "ok"))
        else:
            parts.append((f"{len(fixes)} Reparaturen gefunden. ", "b"))
        for n in a.notes:
            parts.append(("\n• " + n, ""))
        if decide:
            parts.append((f"\n• {len(decide)} Handeinträge weichen vom Kürzel/Code ab – sie bleiben erhalten, "
                          f"können aber einzeln geprüft werden (Kategorie „bitte entscheiden“).", ""))
        if any(i.cat == "warnung" for i in a.items):
            parts.append(("\n• Die Liste kann eine rote Warnmarkierung bekommen, die Unstimmigkeiten künftig sofort "
                          "anzeigt.", ""))
        parts.append(("\nHäkchen setzen/entfernen: Klick auf das Kästchen oder Leertaste · Auf-/Zuklappen: Klick auf "
                      "das Plus-/Minus-Kästchen · Gespeichert wird als neue Datei mit Protokoll (CSV).", ""))
        self._set_summary(parts)

    # ------------------------------------------------------------------ Baum
    def _schedule_filter(self):
        if self._filter_job:
            self.after_cancel(self._filter_job)
        self._filter_job = self.after(350, self.refresh_tree)

    @staticmethod
    def _ctx_text(it):
        return " / ".join(v for v in it.context.values() if v)

    def _match(self, it, needle):
        if not needle:
            return True
        hay = " ".join([it.cell_ref, self._ctx_text(it), it.old_text, it.new_text, it.summary, it.sheet,
                        str(it.row)]).casefold()
        return all(n in hay for n in needle.casefold().split())

    @staticmethod
    def _where(it):
        return "ganze Mappe" if it.row == 0 else f"{it.sheet} · Zeile {it.row}"

    def _chk(self, it):
        if not it.options:
            return self.img["info"]
        return self.img["on"] if it.apply else self.img["off"]

    def refresh_tree(self):
        self._filter_job = None
        if self.analysis is None:
            return
        open_state = {cat: self.tree.item(iid, "open") for cat, iid in self.cat_iids.items()
                      if self.tree.exists(iid)}
        sel = [self.item_by_iid[i].id for i in self.tree.selection() if i in self.item_by_iid]
        self.tree.delete(*self.tree.get_children())
        self.item_by_iid.clear()
        self.cat_iids.clear()
        needle = self.var_filter.get().strip()
        shown = 0
        for cat, items in self.analysis.by_category().items():
            items = [i for i in items if self._match(i, needle)]
            if not items:
                continue
            title, _default, kind = C.CATEGORIES[cat]
            iid = self.tree.insert("", "end", text="", open=open_state.get(cat, len(items) <= 60 or bool(needle)),
                                   tags=("cat", "k_" + kind))
            self.cat_iids[cat] = iid
            self._update_cat_row(cat)
            for it in sorted(items, key=lambda x: (x.sheet != self.analysis.book.order[0], x.sheet, x.row)):
                tags = ("off",) if (it.options and not it.apply) or not it.options else ()
                ciid = self.tree.insert(iid, "end", text=f"  {self._where(it)}", image=self._chk(it),
                                        values=(it.cell_ref, self._ctx_text(it), it.old_text, it.new_text), tags=tags)
                self.item_by_iid[ciid] = it
                shown += 1
        self.lbl_count.configure(text=f"{shown} Einträge")
        if sel:
            want = set(sel)
            again = [iid for iid, it in self.item_by_iid.items() if it.id in want]
            if again:
                self.tree.selection_set(again)
                self.tree.see(again[0])  # klappt ggf. die Kategorie auf
        self._sync_open_images()
        if not self.tree.selection():
            self.show_detail()

    def _items_of(self, cat):
        """Alle Einträge einer Kategorie (zwischengespeichert je Analyse)."""
        if getattr(self, "_cat_cache_for", None) is not self.analysis:
            self._cat_cache = self.analysis.by_category()
            self._cat_cache_for = self.analysis
        return self._cat_cache.get(cat, [])

    def _update_cat_row(self, cat):
        iid = self.cat_iids.get(cat)
        if not iid:
            return
        items = self._items_of(cat)
        title, _d, kind = C.CATEGORIES[cat]
        actionable = [i for i in items if i.options]
        n_on = sum(1 for i in actionable if i.apply)
        if not actionable:
            chk = "info"
        else:
            chk = "on" if n_on == len(actionable) else ("off" if n_on == 0 else "mix")
        pm = "minus" if self.tree.item(iid, "open") else "plus"
        cnt = f"{len(items)}" if not actionable else f"{n_on}/{len(items)}"
        self.tree.item(iid, text=f"  {title}  ({cnt})", image=self.img[f"cat_{pm}_{chk}"])

    def _sync_open_images(self):
        """Plus/Minus-Bild aller Kategorien an den Auf-/Zu-Zustand anpassen (nur wo nötig)."""
        for cat, iid in self.cat_iids.items():
            img = str(self.tree.item(iid, "image")[0]) if self.tree.item(iid, "image") else ""
            is_open = bool(self.tree.item(iid, "open"))
            shows_minus = any(img == str(self.img[f"cat_minus_{c}"]) for c in ("on", "off", "mix", "info"))
            if is_open != shows_minus:
                self._update_cat_row(cat)

    def _in_expander(self, iid, x, y):
        """Liegt der Klick (x, y) auf dem Plus/Minus-Teil des Kategoriebilds?

        Gemessen wird vom rechten Bildrand aus – der ist immer sichtbar, wenn das
        Häkchen sichtbar ist, auch wenn der Baum waagerecht verschoben ist."""
        width = self.pm_w + self.chk_size
        right = x
        while right - x < width and self.tree.identify_element(right + 1, y).endswith("image"):
            right += 1
        left = right - width + 1
        return x - left < self.pm_w

    def _refresh_item_row(self, iid):
        it = self.item_by_iid[iid]
        tags = ("off",) if (it.options and not it.apply) or not it.options else ()
        self.tree.item(iid, text=f"  {self._where(it)}", image=self._chk(it),
                       values=(it.cell_ref, self._ctx_text(it), it.old_text, it.new_text), tags=tags)

    def _on_click(self, event):
        if self.tree.identify_region(event.x, event.y) != "tree":
            return None
        iid = self.tree.identify_row(event.y)
        if not iid:
            return None
        element = self.tree.identify_element(event.x, event.y)
        if not element.endswith("image"):
            return None
        self.tree.focus_set()  # Tastatur (Leertaste, Pfeile) wirkt danach im Baum
        cat = next((c for c, v in self.cat_iids.items() if v == iid), None)
        if cat is not None and self._in_expander(iid, event.x, event.y):
            # Plus/Minus-Kästchen: auf-/zuklappen
            opening = not self.tree.item(iid, "open")
            self.tree.item(iid, open=opening)
            if not opening:
                # wie Tk selbst: Auswahl nicht auf einem jetzt versteckten Unterpunkt lassen
                hidden = set(self.tree.get_children(iid))
                if self.tree.focus() in hidden or hidden & set(self.tree.selection()):
                    self.tree.focus(iid)
                    self.tree.selection_set(iid)
            self._update_cat_row(cat)
            return "break"
        # Häkchen-Kästchen: Zeile auswählen und umschalten
        self.tree.focus(iid)
        self.tree.selection_set(iid)
        self._toggle(iid)
        return "break"

    def _toggle(self, iid, refresh=True):
        """Häkchen eines Eintrags bzw. aller Einträge einer Kategorie umschalten.
        Liefert die betroffene Kategorie (oder None)."""
        if iid in self.item_by_iid:
            it = self.item_by_iid[iid]
            if not it.options:
                return None
            it.apply = not it.apply
            self._refresh_item_row(iid)
            cat = it.cat
        else:
            cat = next((c for c, v in self.cat_iids.items() if v == iid), None)
            if cat is None:
                return None
            items = [i for i in self._items_of(cat) if i.options]
            if not items:
                return None
            target = not all(i.apply for i in items)
            if target and cat == "konflikt":
                if not messagebox.askyesno(APP, "Alle abweichenden Handeinträge durch die jeweils gewählte Option "
                                                "ersetzen?\n\nStandard ist „Formel einsetzen“ – die von Hand "
                                                "eingetragenen Werte gehen dann verloren."):
                    return None
            for i in items:
                i.apply = target
            for ciid in self.tree.get_children(iid):
                self._refresh_item_row(ciid)
        if refresh:
            self._update_cat_row(cat)
            self.show_detail()
        return cat

    def toggle_selected(self):
        sel = self.tree.selection()
        chosen = set(sel)
        cats = set()
        for iid in sel:
            if self.tree.parent(iid) in chosen:
                continue  # Kategorie ist mit ausgewählt und schaltet diesen Eintrag schon mit
            cat = self._toggle(iid, refresh=False)
            if cat:
                cats.add(cat)
        for cat in cats:
            self._update_cat_row(cat)
        self.show_detail()

    def reset_defaults(self):
        for it in self.analysis.items:
            if it.options:
                moved_conflict = it.cat == "verschiebung" and len(it.options) > 1
                it.apply = True if moved_conflict else C.CATEGORIES[it.cat][1]
                it.selected = 0
        self.refresh_tree()
        self.show_detail()

    def select_none(self):
        for it in self.analysis.items:
            if it.options:
                it.apply = False
        self.refresh_tree()
        self.show_detail()

    # ------------------------------------------------------------------ Details
    def show_detail(self):
        if self.analysis is not None:
            self._sync_open_images()  # falls eine Kategorie von Tk selbst aufgeklappt wurde
        sel = self.tree.selection()
        for w in self.opt_frame.winfo_children():
            w.destroy()
        self.rowtree.delete(*self.rowtree.get_children())
        if not sel:
            # nichts ausgewählt: Platzhalter statt veralteter Angaben
            self.d_title.configure(text="Details")
            self.d_sub.configure(text="Wählen Sie links einen Eintrag aus.")
            self._set_dtext("")
            self.chk_apply.pack_forget()
            return
        iid = sel[0]
        if iid not in self.item_by_iid:
            cat = next((c for c, v in self.cat_iids.items() if v == iid), None)
            if cat:
                title, default, kind = C.CATEGORIES[cat]
                n = len(self._items_of(cat))
                self.d_title.configure(text=title)
                self.d_sub.configure(text=f"{n} Einträge · Klick auf das Kästchen schaltet alle ein/aus")
                self._set_dtext(CATEGORY_HELP.get(cat, ""))
                self.chk_apply.pack_forget()
            return
        it = self.item_by_iid[iid]
        self.d_title.configure(text=self._where(it) + (f" · {it.cell_ref}" if it.cell_ref else ""))
        ctx = self._ctx_text(it)
        self.d_sub.configure(text=(C.CATEGORIES[it.cat][0] + (f"\n{ctx}" if ctx else "")))
        self._set_dtext(it.detail)
        if it.options:
            if not self.chk_apply.winfo_ismapped():
                self.chk_apply.pack(anchor="w", pady=(8, 2), before=self.opt_frame)
            self.var_apply.set(it.apply)
        else:
            # reiner Hinweis: kein Häkchen anzeigen (ein deaktiviertes wäre im Dark-Mode grau gerastert)
            self.chk_apply.pack_forget()
            self.var_apply.set(False)
        if len(it.options) > 1:
            ttk.Label(self.opt_frame, text="Lösung:", style="Card.TLabel").pack(anchor="w", pady=(2, 2))
            self.var_opt.set(it.selected)
            for i, opt in enumerate(it.options):
                rb = tk.Radiobutton(self.opt_frame, text=f"  {opt.label}  →  {opt.preview}", value=i,
                                    variable=self.var_opt, command=self._opt_changed, indicatoron=False,
                                    compound="left", image=self.img["radio_off"], selectimage=self.img["radio_on"],
                                    anchor="w", justify="left", wraplength=420, padx=0, pady=2)
                self._style_toggle(rb)
                rb.pack(anchor="w", fill="x", padx=(12, 0))
        self._fill_row(it)

    def _set_dtext(self, text):
        self.d_text.configure(state="normal")
        self.d_text.delete("1.0", "end")
        self.d_text.insert("1.0", text)
        self.d_text.configure(state="disabled")

    def _fill_row(self, it):
        book = self.analysis.book
        if it.sheet not in book.dims or it.row < 1:
            return
        edits = {}
        if it.options:
            edits = it.options[it.selected].edits
        raw = {k: v.raw() for k, v in edits.items()}
        ev = F.Evaluator(C.Overlay(book, raw))
        mr, mc = book.dims[it.sheet]
        for c in range(1, min(mc, 30) + 1):
            head = book.header(it.sheet, c)
            now = F.display(book.shown(it.sheet, it.row, c))
            key = (it.sheet, it.row, c)
            if key in edits:
                v = ev.cell(it.sheet, it.row, c)
                new = F.display(v) if v is not F.UNKNOWN else "(wird berechnet)"
                tag = ("chg",)
            else:
                new, tag = now, ()
            if not now.strip() and not new.strip():
                continue
            self.rowtree.insert("", "end", text=f"{get_column_letter(c)}  {head}", values=(now, new), tags=tag)

    def _apply_changed(self):
        sel = self.tree.selection()
        if sel and sel[0] in self.item_by_iid and self.item_by_iid[sel[0]].options:
            it = self.item_by_iid[sel[0]]
            it.apply = bool(self.var_apply.get())
            self._refresh_item_row(sel[0])
            self._update_cat_row(it.cat)

    def _opt_changed(self):
        sel = self.tree.selection()
        if sel and sel[0] in self.item_by_iid:
            it = self.item_by_iid[sel[0]]
            it.selected = int(self.var_opt.get())
            if not it.apply:
                it.apply = True
                self.var_apply.set(True)
            self._refresh_item_row(sel[0])
            self._update_cat_row(it.cat)
            self.rowtree.delete(*self.rowtree.get_children())
            self._fill_row(it)

    # ------------------------------------------------------------------ Speichern
    def save(self):
        """Dialog: reparieren (alle/ausgewählte/keine) und/oder farbig markieren."""
        if self.analysis is None:
            return
        n = sum(1 for i in self.analysis.items if i.apply and i.options)
        pal = self.pal
        dlg = tk.Toplevel(self)
        dlg.title("Speichern / Exportieren")
        dlg.configure(bg=pal["card"])
        dlg.transient(self)
        dlg.resizable(False, False)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=18)
        frm.pack(fill="both", expand=True)
        ttk.Label(frm, text="Wie soll die neue Datei aussehen?", style="CardTitle.TLabel",
                  font=(T.FAMILY, 12, "bold")).pack(anchor="w", pady=(0, 8))
        mode = tk.StringVar(value="repair" if n else "none")
        mark = tk.BooleanVar(value=n == 0)
        rb1 = tk.Radiobutton(frm, text=f"  Ausgewählte Reparaturen anwenden ({n} angehakt)", value="repair",
                             variable=mode, indicatoron=False, compound="left", image=self.img["radio_off"],
                             selectimage=self.img["radio_on"], anchor="w")
        rb2 = tk.Radiobutton(frm, text="  Nichts reparieren – Inhalt bleibt genau wie im Original", value="none",
                             variable=mode, indicatoron=False, compound="left", image=self.img["radio_off"],
                             selectimage=self.img["radio_on"], anchor="w")
        chk = tk.Checkbutton(frm, text="  Gefundene Stellen farbig markieren", variable=mark, indicatoron=False,
                             compound="left", image=self.img["big_off"], selectimage=self.img["big_on"], anchor="w",
                             font=(T.FAMILY, 10, "bold"))
        for w in (rb1, rb2, chk):
            self._style_toggle(w)
        if not n:
            rb1.configure(state="disabled")
        rb1.pack(anchor="w", fill="x", pady=2)
        rb2.pack(anchor="w", fill="x", pady=2)
        chk.pack(anchor="w", fill="x", pady=(12, 2))
        legend = tk.Frame(frm, bg=pal["card"])
        legend.pack(anchor="w", padx=(28, 0), pady=(2, 6))
        for color, text in ((C.MARK_REPAIRED, "repariert"), (C.MARK_ERROR, "Fehler – nicht repariert"),
                            (C.MARK_HINT, "Hinweis / Entscheidung offen")):
            tk.Label(legend, text="   ", bg="#" + color, relief="solid", bd=1).pack(side="left")
            tk.Label(legend, text=f" {text}    ", bg=pal["card"], fg=pal["sub"]).pack(side="left")
        ttk.Label(frm, text="Welche Reparaturen angewendet werden, legen die Häkchen in der Liste fest. "
                            "Zu jeder Datei wird ein Protokoll (CSV) mit allen Befunden gespeichert.",
                  style="CardSub.TLabel", wraplength=470, justify="left").pack(anchor="w", pady=(4, 12))
        btns = ttk.Frame(frm, style="Card.TFrame")
        btns.pack(fill="x")
        choice = {}

        def go():
            choice.update(repair=mode.get() == "repair", mark=bool(mark.get()))
            dlg.destroy()

        ttk.Button(btns, text="Speichern unter …", style="Accent.TButton", command=go).pack(side="right")
        ttk.Button(btns, text="Abbrechen", command=dlg.destroy).pack(side="right", padx=(0, 8))
        dlg.bind("<Escape>", lambda e: dlg.destroy())
        self._center(dlg)
        dlg.grab_set()
        self.wait_window(dlg)
        if not choice:
            return
        repair, do_mark = choice["repair"], choice["mark"]
        if not repair and not do_mark:
            messagebox.showinfo(APP, "Ohne Reparatur und ohne Markierung entstünde nur eine unveränderte Kopie.")
            return
        suffix = ("_repariert" if repair else "") + ("_markiert" if do_mark else "")
        base, ext = os.path.splitext(self.path)
        out = filedialog.asksaveasfilename(
            title="Fundliste speichern unter", defaultextension=".xlsx",
            initialdir=os.path.dirname(self.path), initialfile=os.path.basename(base) + suffix + ".xlsx",
            filetypes=[("Excel-Arbeitsmappe", "*.xlsx")])
        if not out:
            return
        same = os.path.normcase(os.path.abspath(out)) == os.path.normcase(os.path.abspath(self.path))
        if same and not messagebox.askyesno(
                APP, "Die Originaldatei überschreiben?\n\nVorher wird automatisch eine Sicherungskopie "
                     "(…_Sicherung_Datum.xlsx) im selben Ordner angelegt."):
            return
        analysis, src = self.analysis, self.path

        def work(say):
            target = out
            backup = None
            if same:
                stamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
                backup = f"{base}_Sicherung_{stamp}{ext}"
                shutil.copy2(src, backup)
                fd, target = tempfile.mkstemp(suffix=".xlsx", dir=os.path.dirname(src))
                os.close(fd)
            edits, results, proto = C.apply_and_save(analysis, target, progress=say, repair=repair, mark=do_mark)
            if same:
                os.replace(target, out)
                proto_new = os.path.splitext(out)[0] + "_Protokoll.csv"
                if proto and os.path.exists(proto):
                    os.replace(proto, proto_new)
                proto = proto_new
            return out, len(edits), proto, backup, (n if repair else 0), do_mark

        self.run_bg(work, self._saved, "Speichere …")

    def _saved(self, res):
        out, ncells, proto, backup, n, marked = res
        self.set_busy(False, f"Gespeichert: {out}")
        if n:
            msg = f"Fertig! {n} Reparaturen angewendet ({ncells} Zellen)."
        else:
            msg = "Fertig! Es wurde nichts repariert – der Inhalt entspricht dem Original."
        if marked:
            msg += "\nDie gefundenen Stellen sind farbig markiert."
        msg += f"\n\nDatei:\n{out}\n\nProtokoll:\n{proto}"
        if backup:
            msg += f"\n\nSicherung des Originals:\n{backup}"
        msg += "\n\nOrdner jetzt öffnen?"
        if messagebox.askyesno(APP, msg):
            open_path(os.path.dirname(out))

    # ------------------------------------------------------------------ Info & Lizenz
    def _center(self, dlg):
        dlg.update_idletasks()
        x = self.winfo_rootx() + max(0, (self.winfo_width() - dlg.winfo_reqwidth()) // 2)
        y = self.winfo_rooty() + max(0, (self.winfo_height() - dlg.winfo_reqheight()) // 3)
        dlg.geometry(f"+{x}+{y}")
        T.set_titlebar_dark(dlg, self.mode == "dark")

    def show_info(self):
        pal = self.pal
        dlg = tk.Toplevel(self)
        dlg.title(f"Info & Lizenz – {APP}")
        dlg.configure(bg=pal["card"])
        dlg.transient(self)
        frm = ttk.Frame(dlg, style="Card.TFrame", padding=16)
        frm.pack(fill="both", expand=True)
        ttk.Label(frm, text=f"{APP} (v{VERSION})", style="CardTitle.TLabel",
                  font=(T.FAMILY, 13, "bold")).pack(anchor="w")
        ttk.Label(frm, text="Formeln, verrutschte Spalten und Unstimmigkeiten in Fundlisten reparieren",
                  style="CardSub.TLabel").pack(anchor="w", pady=(0, 8))
        btns = ttk.Frame(frm, style="Card.TFrame")
        btns.pack(side="bottom", fill="x", pady=(12, 0))
        txt = tk.Text(frm, wrap="word", width=86, height=22, relief="flat", font=(T.FAMILY, 9), padx=10, pady=10,
                      bg=pal["field"], fg=pal["fg"], highlightthickness=0)
        txt.insert("1.0", LICENSE_TEXT)
        txt.configure(state="disabled")
        txt.pack(fill="both", expand=True)
        tk.Button(btns, text="☕ Unterstützen", relief="flat", bd=0,
                  padx=12, pady=5, cursor="hand2", bg=pal["paypal_bg"], fg=pal["paypal_fg"],
                  activebackground=pal["accent"], activeforeground="#ffffff", font=(T.FAMILY, 9, "bold"),
                  command=lambda: webbrowser.open(PAYPAL_URL)).pack(side="left")
        ttk.Button(btns, text="Quelltext auf GitHub", command=lambda: webbrowser.open(REPO_URL)).pack(
            side="left", padx=(8, 0))
        ttk.Button(btns, text="Schließen", command=dlg.destroy).pack(side="right")
        dlg.bind("<Escape>", lambda e: dlg.destroy())
        self._center(dlg)


CATEGORY_HELP = {
    "verschiebung": ("In dieser Spalte wurden Zellen eingefügt oder gelöscht, dadurch stehen Material/Ansprache … "
                     "in der falschen Zeile. Von Hand eingetragene Werte werden an ihre richtige Zeile "
                     "zurückgeschoben, Formeln neu gesetzt."),
    "bezug": ("Die Formel holt ihren Wert aus einer anderen Zeile (z. B. dem Kürzel der Zeile darüber). Sie wird so "
              "korrigiert, dass sie sich auf die eigene Zeile bezieht."),
    "fehlend": "Die Formel fehlt, obwohl ein Kürzel/Code eingetragen ist. Sie wird ergänzt.",
    "wert_gleich": ("Hier steht ein fest eingetippter Wert, der genau dem entspricht, was die Formel liefern würde. "
                    "Die Formel wird wiederhergestellt – sichtbar ändert sich nichts."),
    "leerwert": "Hier stehen nur Leerzeichen statt der Formel. Die Formel wird wiederhergestellt.",
    "summe": "Die Summenformel endet zu früh und zählt die unteren Zeilen nicht mit.",
    "fremdformel": "Eine Formel aus einer anderen Spalte wurde versehentlich hierher kopiert und wird entfernt.",
    "bereich": "Die Nachschlageliste ist länger geworden als der Bereich, den die Formeln durchsuchen.",
    "warnung": ("Baut eine bedingte Formatierung ein: Zellen werden rot markiert, sobald Material, Ansprache oder "
                "Datierung nicht zum Kürzel bzw. Datkode passen oder ein Kürzel/Code unbekannt ist. Funktioniert "
                "auch für künftig eingetragene Zeilen (Excel, LibreOffice, Google Tabellen)."),
    "konflikt": ("Von Hand eingetragene Werte, die nicht zum Kürzel/Code passen (z. B. eine genauere Ansprache). "
                 "Standardmäßig bleiben sie erhalten. Wählen Sie einen Eintrag aus, um ihn durch die Formel zu "
                 "ersetzen oder – falls möglich – das passende Kürzel einzusetzen."),
    "uebertrag": ("Formeln, die den Wert der Zeile darüber übernehmen (z. B. „AnspracheVon“, „Datum“), zeigen auf "
                  "falsche Zeilen oder #REF!. Optional: Nach der Korrektur wird der oben eingetragene Wert nach "
                  "unten weitergereicht – bitte vorher prüfen."),
    "aktivitaet": ("Die Aktivitätsnummer weicht von der häufigsten ab – oft durch Herunterziehen (Excel zählt dann "
                   "hoch) oder abweichende Schreibweise. Nur vereinheitlichen, wenn die Funde wirklich zu dieser "
                   "Aktivität gehören."),
    "unbekannt": "Diese Kürzel/Codes stehen nicht in der Nachschlageliste. Bitte in der Liste korrigieren oder ergänzen.",
}


def main():
    initial = sys.argv[1] if len(sys.argv) > 1 else None
    app = App(initial)
    app.mainloop()


if __name__ == "__main__":
    main()
