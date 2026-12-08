#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Ordner-Organigramm mit Fenster
==============================

Ordner auswählen, Tiefe wählen, auf "Erstellen" klicken. Die eigentliche Arbeit
macht ordner_organigramm_v2.py, dieses Fenster sammelt nur die Einstellungen ein.
Zum Verteilen als .exe: bauen.bat
"""

from __future__ import annotations

import ctypes
import json
import os
import queue
import sys
import threading
import time
import tkinter as tk
import webbrowser
from tkinter import filedialog, font, messagebox, ttk

import ordner_organigramm_v2 as kern
import web_veroeffentlichen as web
import windows_schluessel as schluesselspeicher

TITEL = "Ordner-Organigramm"
QUELLCODE_URL = "https://github.com/kobi-tools/organigramm_python"

# Anzeige -> (Papierformat, Spalten)
PAPIERE = {
    "A4 quer": ("A4 landscape", 6),
    "A4 hoch": ("A4 portrait", 4),
    "A3 quer": ("A3 landscape", 6),
}

TIEFEN = {
    "1 Ebene": 1,
    "2 Ebenen": 2,
    "3 Ebenen": 3,
    "4 Ebenen": 4,
    "5 Ebenen": 5,
    "6 Ebenen": 6,
    "Alle Ebenen": 0,
}

# Vorgeschlagene Überschrift für die leere Spalte, in die sich Mitarbeiter eintragen
SPALTE_VORSCHLAG = "Zuständig"


def ressource(name: str) -> str:
    """Pfad zu einer mitgelieferten Datei, im Skript wie in der .exe."""
    return os.path.join(getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__))), name)


def tiefe_text(tiefe: int) -> str:
    return next((text for text, wert in TIEFEN.items() if wert == tiefe), "4 Ebenen")


# ----------------------------------------------------------------------------
# Fortschritt: Die Ordnerzahl vom letzten Mal dient als Schätzung für Balken und Restzeit
# ----------------------------------------------------------------------------

def ordnerzahl_schluessel(ordner: str, tiefe: int) -> str:
    pfad = os.path.abspath(os.path.expandvars(os.path.expanduser(ordner)))
    return f"{os.path.normcase(pfad)}|{tiefe}"


def ordnerzahlen_datei():
    return web.programm_ordner() / "ordnerzahlen.json"


def ordnerzahl_laden(ordner: str, tiefe: int) -> int:
    try:
        zahl = json.loads(ordnerzahlen_datei().read_text(encoding="utf-8")).get(ordnerzahl_schluessel(ordner, tiefe))
    except (OSError, ValueError, AttributeError):
        return 0
    return zahl if type(zahl) is int and zahl > 0 else 0


def ordnerzahl_merken(ordner: str, tiefe: int, anzahl: int):
    datei = ordnerzahlen_datei()
    try:
        zahlen = json.loads(datei.read_text(encoding="utf-8"))
        if not isinstance(zahlen, dict):
            raise ValueError
    except (OSError, ValueError):
        zahlen = {}
    zahlen[ordnerzahl_schluessel(ordner, tiefe)] = anzahl
    try:
        datei.parent.mkdir(parents=True, exist_ok=True)
        datei.write_text(json.dumps(zahlen, ensure_ascii=False, indent=1), encoding="utf-8")
    except OSError:
        pass


def zahl(n: int) -> str:
    return f"{n:,}".replace(",", ".")


def dauer_text(sekunden: float) -> str:
    if sekunden < 45:
        return "weniger als 1 Min."
    return f"ca. {max(1, round(sekunden / 60))} Min."


def fortschritt_text(anzahl: int, erwartet: int, sekunden: float) -> str:
    """„12.500 von ca. 31.000 Ordnern · noch ca. 2 Min.“ oder ohne Schätzung mit Laufzeit."""
    if erwartet and anzahl <= erwartet:
        text = f"{zahl(anzahl)} von ca. {zahl(erwartet)} Ordnern"
        if sekunden >= 3 and anzahl >= 100:
            text += f" · noch {dauer_text((erwartet - anzahl) * sekunden / anzahl)}"
        return text
    text = f"{zahl(anzahl)} Ordner gelesen"
    if erwartet:
        text += ", mehr als beim letzten Mal"
    return f"{text} · {int(sekunden // 60)}:{int(sekunden % 60):02d}"


class Fenster(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(TITEL)
        self.resizable(True, False)
        self.minsize(560, 0)
        try:
            self.iconbitmap(ressource("organigramm.ico"))
        except tk.TclError:
            pass

        stil = ttk.Style(self)
        if "vista" in stil.theme_names():
            stil.theme_use("vista")
        font.nametofont("TkDefaultFont").configure(size=10)
        font.nametofont("TkTextFont").configure(size=10)
        stil.configure("Ueberschrift.TLabel", font=("Segoe UI Semibold", 15))
        stil.configure("Hinweis.TLabel", foreground="#5b6b7c")
        stil.configure("Link.TLabel", foreground="#2f6fdb", font=("Segoe UI", 9, "underline"))
        stil.configure("Haupt.TButton", font=("Segoe UI Semibold", 10), padding=(18, 6))

        self.nachrichten = queue.Queue()
        self.laeuft = False
        self.abbruch = threading.Event()
        self.lesen = {}
        self.ergebnis = None

        self.ordner = tk.StringVar(value=kern.ORDNER)
        self.tiefe = tk.StringVar(value=tiefe_text(kern.MAX_TIEFE))
        self.ziel = tk.StringVar(value=str(kern.desktop_ordner()))
        self.excel = tk.BooleanVar(value=kern.EXCEL_ERSTELLEN)
        self.word = tk.BooleanVar(value=kern.WORD_ERSTELLEN)
        self.spalte_an = tk.BooleanVar(value=bool(kern.EIGENE_SPALTE))
        self.spalte = tk.StringVar(value=kern.EIGENE_SPALTE or SPALTE_VORSCHLAG)
        self.erweitert = tk.BooleanVar(value=False)
        self.ueberschrift = tk.StringVar(value=kern.TITEL)
        self.untertitel = tk.StringVar(value=kern.UNTERTITEL)
        self.papier = tk.StringVar(value="A4 quer")
        self.max_ordner = tk.StringVar(value=str(kern.MAX_PRO_ORDNER))
        self.max_haupt = tk.StringVar(value=str(kern.MAX_UNTER_HAUPTORDNER))
        self.alles = tk.BooleanVar(value=False)
        self.zusammenfassen = tk.BooleanVar(value=kern.GLEICHE_ZUSAMMENFASSEN)
        self.dateien = tk.BooleanVar(value=kern.DATEIEN_ZAEHLEN)
        self.pfad = tk.BooleanVar(value=kern.PFAD_ANZEIGEN)
        self.status = tk.StringVar(value="Bereit.")

        self.baue_oberflaeche()
        self.protocol("WM_DELETE_WINDOW", self.schliessen)
        self.bind("<Return>", lambda _: self.starten())

    # ------------------------------------------------------------------------
    # Oberfläche
    # ------------------------------------------------------------------------

    def baue_oberflaeche(self):
        rahmen = ttk.Frame(self, padding=(18, 14, 18, 14))
        rahmen.grid(sticky="nsew")
        self.columnconfigure(0, weight=1)
        rahmen.columnconfigure(1, weight=1)

        ttk.Label(rahmen, text=TITEL, style="Ueberschrift.TLabel").grid(row=0, column=0, columnspan=3, sticky="w")
        ttk.Label(
            rahmen, style="Hinweis.TLabel",
            text="Erstellt aus einem Ordner eine Übersicht zum Verschicken. Der Ordner selbst wird nicht verändert.",
        ).grid(row=1, column=0, columnspan=3, sticky="w", pady=(2, 12))

        self.zeile_pfad(rahmen, 2, "Ordner:", self.ordner, "Welcher Ordner soll dargestellt werden?")

        ttk.Label(rahmen, text="Tiefe:").grid(row=3, column=0, sticky="w", pady=4)
        ttk.Combobox(
            rahmen, textvariable=self.tiefe, values=list(TIEFEN), state="readonly", width=14,
        ).grid(row=3, column=1, sticky="w", padx=(8, 8), pady=4)

        self.zeile_pfad(rahmen, 4, "Speichern in:", self.ziel, "Wohin sollen die Ergebnisse?")

        ttk.Label(rahmen, text="Als Tabelle:").grid(row=5, column=0, sticky="nw", pady=4)
        tabelle = ttk.Frame(rahmen)
        tabelle.grid(row=5, column=1, columnspan=2, sticky="w", padx=(8, 0), pady=4)
        # Jede Zeile in einem eigenen Rahmen, sonst zieht die untere die obere auseinander
        formate = ttk.Frame(tabelle)
        formate.grid(row=0, column=0, sticky="w")
        ttk.Checkbutton(formate, text="Excel", variable=self.excel).grid(row=0, column=0)
        ttk.Checkbutton(formate, text="Word", variable=self.word).grid(row=0, column=1, padx=(14, 0))
        ttk.Label(
            formate, style="Hinweis.TLabel", text="Listet alle Ordner bis zur gewählten Tiefe auf, zum Austeilen.",
        ).grid(row=0, column=2, padx=(14, 0))
        eigene = ttk.Frame(tabelle)
        eigene.grid(row=1, column=0, sticky="w", pady=(6, 0))
        ttk.Checkbutton(
            eigene, text="Leere Spalte zum Eintragen:", variable=self.spalte_an, command=self.spalte_umschalten,
        ).grid(row=0, column=0)
        self.feld_spalte = ttk.Entry(eigene, textvariable=self.spalte, width=22)
        self.feld_spalte.grid(row=0, column=1, padx=(8, 0))
        ttk.Label(eigene, style="Hinweis.TLabel", text="Überschrift frei wählbar, mehrere mit ; trennen").grid(
            row=0, column=2, padx=(12, 0))
        self.spalte_umschalten()

        ttk.Checkbutton(
            rahmen, text="Erweiterte Einstellungen", variable=self.erweitert, command=self.erweitert_umschalten,
        ).grid(row=6, column=0, columnspan=3, sticky="w", pady=(8, 2))

        self.bereich_erweitert = self.baue_erweitert(rahmen)
        self.bereich_erweitert.grid(row=7, column=0, columnspan=3, sticky="ew", pady=(2, 4))
        self.bereich_erweitert.grid_remove()

        ttk.Separator(rahmen).grid(row=8, column=0, columnspan=3, sticky="ew", pady=(10, 10))

        self.balken = ttk.Progressbar(rahmen, mode="determinate", maximum=100)
        self.balken.grid(row=9, column=0, columnspan=3, sticky="ew")
        self.statuszeile = ttk.Label(rahmen, textvariable=self.status, wraplength=620, justify="left")
        self.statuszeile.grid(row=10, column=0, columnspan=3, sticky="w", pady=(6, 10))
        rahmen.bind("<Configure>", lambda e: self.statuszeile.configure(wraplength=max(e.width - 40, 300)))

        aktionen = ttk.Frame(rahmen)
        aktionen.grid(row=11, column=0, columnspan=3, sticky="ew")
        aktionen.columnconfigure(0, weight=1)
        self.knopf_web = ttk.Button(aktionen, text="Web veröffentlichen …", command=self.web_starten)
        self.knopf_web.grid(row=0, column=0, sticky="w", padx=(0, 12))
        knoepfe = ttk.Frame(aktionen)
        knoepfe.grid(row=0, column=1, sticky="e")
        self.knopf_ergebnis = ttk.Button(knoepfe, text="Ergebnis öffnen ▾", command=self.ergebnis_waehlen, state="disabled")
        self.knopf_ergebnis.grid(row=0, column=0, padx=(0, 6))
        self.menue_ergebnis = tk.Menu(self, tearoff=False)
        self.knopf_ziel = ttk.Button(knoepfe, text="Speicherort öffnen", command=self.ziel_oeffnen, state="disabled")
        self.knopf_ziel.grid(row=0, column=1, padx=(0, 12))
        self.knopf_start = ttk.Button(knoepfe, text="Erstellen", style="Haupt.TButton", command=self.starten)
        self.knopf_start.grid(row=0, column=2)
        self.knopf_abbrechen = ttk.Button(knoepfe, text="Abbrechen", command=self.abbrechen)
        self.knopf_abbrechen.grid(row=0, column=3, padx=(6, 0))
        self.knopf_abbrechen.grid_remove()
        self.knopf_start.focus_set()

        link = ttk.Label(rahmen, text="Quellcode: Github", style="Link.TLabel", cursor="hand2")
        link.grid(row=12, column=0, columnspan=3, sticky="sw", pady=(8, 0))
        link.bind("<Button-1>", lambda _: self.quellcode_oeffnen())

    def zeile_pfad(self, eltern, zeile: int, text: str, variable: tk.StringVar, frage: str):
        ttk.Label(eltern, text=text).grid(row=zeile, column=0, sticky="w", pady=4)
        ttk.Entry(eltern, textvariable=variable, width=62).grid(row=zeile, column=1, sticky="ew", padx=8, pady=4)
        ttk.Button(
            eltern, text="Auswählen ...", command=lambda: self.ordner_waehlen(variable, frage),
        ).grid(row=zeile, column=2, pady=4)

    def baue_erweitert(self, eltern) -> ttk.Frame:
        f = ttk.LabelFrame(eltern, padding=(10, 6, 10, 8))
        f.columnconfigure(1, weight=1)

        ttk.Label(f, text="Überschrift:").grid(row=0, column=0, sticky="w", pady=(3, 0))
        ttk.Entry(f, textvariable=self.ueberschrift).grid(row=0, column=1, columnspan=3, sticky="ew", padx=(8, 0), pady=(3, 0))
        ttk.Label(f, text="Leer lassen = „Ordnerstruktur <Ordnername>“", style="Hinweis.TLabel").grid(
            row=1, column=1, columnspan=3, sticky="w", padx=(8, 0), pady=(0, 3))
        ttk.Label(f, text="Untertitel:").grid(row=2, column=0, sticky="w", pady=3)
        ttk.Entry(f, textvariable=self.untertitel).grid(row=2, column=1, columnspan=3, sticky="ew", padx=(8, 0), pady=3)

        ttk.Label(f, text="Papierformat:").grid(row=3, column=0, sticky="w", pady=(8, 3))
        ttk.Combobox(f, textvariable=self.papier, values=list(PAPIERE), state="readonly", width=10).grid(
            row=3, column=1, sticky="w", padx=(8, 0), pady=(8, 3))

        ttk.Label(f, text="Unterordner je Ordner:").grid(row=4, column=0, sticky="w", pady=3)
        self.feld_ordner = ttk.Spinbox(f, from_=1, to=200, textvariable=self.max_ordner, width=6)
        self.feld_ordner.grid(row=4, column=1, sticky="w", padx=(8, 0), pady=3)
        ttk.Label(f, text="Direkt unter Hauptordnern:").grid(row=5, column=0, sticky="w", pady=3)
        self.feld_haupt = ttk.Spinbox(f, from_=1, to=200, textvariable=self.max_haupt, width=6)
        self.feld_haupt.grid(row=5, column=1, sticky="w", padx=(8, 0), pady=3)

        ttk.Checkbutton(
            f, text="Nichts kürzen, alle Ordner auflisten (wird schnell mehrseitig)",
            variable=self.alles, command=self.grenzen_umschalten,
        ).grid(row=6, column=0, columnspan=4, sticky="w", pady=(6, 1))
        ttk.Checkbutton(f, text="Gleich aufgebaute Ordner zusammenfassen", variable=self.zusammenfassen).grid(
            row=7, column=0, columnspan=4, sticky="w", pady=1)
        ttk.Checkbutton(f, text="Anzahl Dateien je Ordner anzeigen", variable=self.dateien).grid(
            row=8, column=0, columnspan=4, sticky="w", pady=1)
        ttk.Checkbutton(f, text="Pfad oben im Dokument anzeigen", variable=self.pfad).grid(
            row=9, column=0, columnspan=4, sticky="w", pady=1)
        return f

    def erweitert_umschalten(self):
        if self.erweitert.get():
            self.bereich_erweitert.grid()
        else:
            self.bereich_erweitert.grid_remove()
        # Hat jemand das Fenster schon breiter gezogen, passt Tk die Höhe nicht mehr selbst an
        self.update_idletasks()
        self.geometry(f"{self.winfo_width()}x{self.winfo_reqheight()}")

    def spalte_umschalten(self):
        self.feld_spalte.configure(state="normal" if self.spalte_an.get() else "disabled")

    def grenzen_umschalten(self):
        zustand = "disabled" if self.alles.get() else "normal"
        self.feld_ordner.configure(state=zustand)
        self.feld_haupt.configure(state=zustand)

    def ordner_waehlen(self, variable: tk.StringVar, frage: str):
        start = variable.get().strip()
        gewaehlt = filedialog.askdirectory(
            parent=self, title=frage, mustexist=True, initialdir=start if os.path.isdir(start) else None,
        )
        if gewaehlt:
            variable.set(os.path.normpath(gewaehlt))

    # ------------------------------------------------------------------------
    # Ablauf
    # ------------------------------------------------------------------------

    def argumente(self):
        """Baut aus den Eingaben die Argumente für den Kern. None bei falschen Eingaben."""
        ordner = self.ordner.get().strip().strip('"').strip()
        ziel = self.ziel.get().strip().strip('"').strip()
        if not ordner:
            messagebox.showinfo(TITEL, "Bitte zuerst einen Ordner auswählen.", parent=self)
            return None
        if not ziel:
            messagebox.showinfo(TITEL, "Bitte auswählen, wo die Ergebnisse gespeichert werden sollen.", parent=self)
            return None

        if self.alles.get():
            max_ordner, max_haupt = 0, 0
        else:
            try:
                max_ordner, max_haupt = int(self.max_ordner.get()), int(self.max_haupt.get())
                if max_ordner < 1 or max_haupt < 1:
                    raise ValueError
            except ValueError:
                messagebox.showinfo(
                    TITEL, "Bei den erweiterten Einstellungen bitte ganze Zahlen ab 1 eintragen.", parent=self,
                )
                return None

        eigene_spalte = self.spalte.get().strip() if self.spalte_an.get() else ""
        if self.spalte_an.get() and not eigene_spalte.replace(";", "").strip():
            messagebox.showinfo(
                TITEL, "Bitte eine Überschrift für die Spalte zum Eintragen angeben, zum Beispiel "
                       f"„{SPALTE_VORSCHLAG}“.", parent=self,
            )
            return None

        papier, spalten = PAPIERE[self.papier.get()]
        teile = [
            f"--tiefe={TIEFEN[self.tiefe.get()]}",
            f"--spalten={spalten}",
            f"--papier={papier}",
            f"--max={max_ordner}",
            f"--max-haupt={max_haupt}",
            f"--ausgabe={ziel}",
            f"--titel={self.ueberschrift.get()}",
            f"--untertitel={self.untertitel.get()}",
            f"--eigene-spalte={eigene_spalte}",
            "--nicht-oeffnen",
        ]
        if not self.zusammenfassen.get():
            teile.append("--nicht-zusammenfassen")
        if self.dateien.get():
            teile.append("--dateien")
        if not self.pfad.get():
            teile.append("--ohne-pfad")
        if not self.excel.get():
            teile.append("--kein-excel")
        if not self.word.get():
            teile.append("--kein-word")
        return teile + ["--", ordner]

    def starten(self):
        if self.laeuft:
            return
        teile = self.argumente()
        if teile is None:
            return
        self.ergebnis = None
        self.knopf_ergebnis.configure(state="disabled")
        self.knopf_ziel.configure(state="disabled")
        self.arbeit_beginnen(teile[-1], TIEFEN[self.tiefe.get()], "Lese Ordnerstruktur …")
        threading.Thread(target=self.arbeiten, args=(teile,), daemon=True).start()
        self.after(100, self.nachrichten_holen)

    def arbeit_beginnen(self, ordner: str, tiefe: int, text: str):
        self.laeuft = True
        self.abbruch = threading.Event()
        self.lesen = {"ordner": ordner, "tiefe": tiefe, "text": text, "start": time.monotonic(),
                      "erwartet": ordnerzahl_laden(ordner, tiefe)}
        self.knopf_start.configure(state="disabled")
        self.knopf_web.configure(state="disabled")
        self.knopf_abbrechen.configure(state="normal")
        self.knopf_abbrechen.grid()
        if self.lesen["erwartet"]:
            self.balken.configure(mode="determinate", value=0)
        else:
            self.balken.configure(mode="indeterminate", value=0)
            self.balken.start(12)
        self.status.set(text)

    def fortschritt_melden(self, anzahl: int, fertig: bool):
        """Läuft im Lese-Thread und reicht den Stand an das Fenster weiter."""
        self.nachrichten.put(("fortschritt", (anzahl, fertig)))

    def fortschritt_zeigen(self, anzahl: int, fertig: bool):
        lesen = self.lesen
        if fertig:
            ordnerzahl_merken(lesen["ordner"], lesen["tiefe"], anzahl)
            # Hochladen oder PDF lassen sich nicht abbrechen
            self.knopf_abbrechen.grid_remove()
            self.balken.configure(mode="indeterminate")
            self.balken.start(12)
            return
        if self.abbruch.is_set():
            return
        erwartet = lesen["erwartet"]
        if erwartet:
            self.balken.configure(value=min(99, 100 * anzahl / erwartet))
        sekunden = time.monotonic() - lesen["start"]
        self.status.set(f"{lesen['text']} {fortschritt_text(anzahl, erwartet, sekunden)}")

    def abbrechen(self):
        self.abbruch.set()
        self.knopf_abbrechen.configure(state="disabled")
        self.status.set("Wird abgebrochen …")

    def abgebrochen(self, status: str):
        self.arbeit_beendet(False)
        self.status.set(status)

    def web_starten(self):
        if self.laeuft:
            return
        ordner = self.ordner.get().strip().strip('"').strip()
        if not ordner:
            messagebox.showinfo(TITEL, "Bitte zuerst einen Ordner auswählen.", parent=self)
            return
        tiefe_text = self.tiefe.get()
        dialog = tk.Toplevel(self)
        dialog.title("Web veröffentlichen")
        dialog.transient(self)
        dialog.resizable(True, False)
        dialog.columnconfigure(0, weight=1)
        dialog.grab_set()
        rahmen = ttk.Frame(dialog, padding=18)
        rahmen.grid(sticky="nsew")
        rahmen.columnconfigure(0, weight=1)
        ziel = tk.StringVar(master=dialog, value=web.gespeichertes_ziel())
        schluessel = tk.StringVar(master=dialog)
        merken = tk.BooleanVar(master=dialog, value=schluesselspeicher.VERFUEGBAR)
        einstellungen = web.einstellungen_laden()
        modus = tk.StringVar(master=dialog, value=web.MODI[einstellungen["modus"]])
        ttk.Label(rahmen, text=f"{ordner} · {tiefe_text}", wraplength=420).grid(row=0, column=0, sticky="w")
        ttk.Label(rahmen, text="Adresse der Ablage").grid(row=1, column=0, sticky="w", pady=(12, 2))
        adresse = ttk.Entry(rahmen, textvariable=ziel, width=50)
        adresse.grid(row=2, column=0, sticky="ew")
        ttk.Label(rahmen, text="Veröffentlichungsschlüssel").grid(row=3, column=0, sticky="w", pady=(12, 2))
        passwort = ttk.Entry(rahmen, textvariable=schluessel, show="•")
        passwort.grid(row=4, column=0, sticky="ew")
        if schluesselspeicher.VERFUEGBAR:
            ttk.Checkbutton(
                rahmen, text="Schlüssel auf diesem Rechner merken", variable=merken,
            ).grid(row=5, column=0, sticky="w", pady=(8, 0))

        ttk.Label(rahmen, text="Ablageregeln aus anderen Quellen (z. B. gleicher Ordner auf anderem Laufwerk)").grid(
            row=6, column=0, sticky="w", pady=(14, 2))
        regelzeile = ttk.Frame(rahmen)
        regelzeile.grid(row=7, column=0, sticky="ew")
        ttk.Combobox(regelzeile, textvariable=modus, values=list(web.MODI.values()), state="readonly",
                     width=38).grid(row=0, column=0, sticky="w")
        if einstellungen["gemerkt"]:
            def vergessen():
                einstellungen["gemerkt"] = {}
                web.einstellungen_speichern(einstellungen)
                knopf_vergessen.destroy()
            knopf_vergessen = ttk.Button(
                regelzeile, text=f"Gemerkte Antworten vergessen ({len(einstellungen['gemerkt'])})", command=vergessen)
            knopf_vergessen.grid(row=0, column=1, padx=(8, 0))
        aktionen = ttk.Frame(rahmen)
        aktionen.grid(row=8, column=0, sticky="e", pady=(14, 0))

        bisheriges_ziel = None

        def schluessel_laden(*_):
            nonlocal bisheriges_ziel
            try:
                server = web.server_adresse(ziel.get())
            except ValueError:
                server = None
            if server == bisheriges_ziel:
                return
            bisheriges_ziel = server
            gespeichert = ""
            if server:
                try:
                    gespeichert = schluesselspeicher.lesen(server)
                except (OSError, UnicodeError):
                    pass
            schluessel.set(gespeichert)

        ziel.trace_add("write", schluessel_laden)
        schluessel_laden()

        def senden(_event=None):
            try:
                server = web.server_adresse(ziel.get())
                schluessel_text = schluessel.get().strip()
                if not schluessel_text:
                    raise ValueError("Bitte den Veröffentlichungsschlüssel eingeben.")
            except ValueError as fehler:
                messagebox.showinfo(dialog.title(), str(fehler), parent=dialog)
                return "break"
            schluessel_merken = merken.get()
            einstellungen["modus"] = next(k for k, text in web.MODI.items() if text == modus.get())
            web.einstellungen_speichern(einstellungen)
            dialog.destroy()
            self.arbeit_beginnen(ordner, TIEFEN[tiefe_text], "Lese den Ordnerbaum für die Website …")
            threading.Thread(
                target=self.web_arbeiten,
                args=(ordner, TIEFEN[tiefe_text], server, schluessel_text, schluessel_merken),
                daemon=True,
            ).start()
            self.after(100, self.nachrichten_holen)
            return "break"

        ttk.Button(aktionen, text="Abbrechen", command=dialog.destroy).grid(row=0, column=0, padx=(0, 8))
        ttk.Button(aktionen, text="Veröffentlichen", style="Haupt.TButton", command=senden).grid(row=0, column=1)
        dialog.bind("<Return>", senden)
        dialog.bind("<Escape>", lambda _: dialog.destroy())
        (passwort if ziel.get() else adresse).focus_set()

    def web_arbeiten(self, ordner, tiefe, server, schluessel, merken):
        try:
            # Den Zwischenstand liefert fortschritt_melden, die Textmeldungen braucht es hier nicht
            struktur = kern.struktur_lesen(ordner, tiefe, lambda _: None, self.fortschritt_melden, self.abbruch)
            self.nachrichten.put(("status", "Übertrage Ordnerbaum an die Website …"))
            adresse, antwort = web.veroeffentliche(server, schluessel, struktur)
        except kern.Abgebrochen:
            self.nachrichten.put(("abgebrochen", "Abgebrochen. Es wurde nichts veröffentlicht."))
            return
        except (OSError, ValueError, RecursionError) as fehler:
            self.nachrichten.put(("web_fehler", str(fehler)))
            return
        status = "Ordnerstruktur veröffentlicht."
        try:
            schluesselspeicher.speichern(adresse, schluessel if merken else "")
        except OSError:
            status = "Veröffentlicht. Windows konnte den gespeicherten Schlüssel nicht aktualisieren."
        veroeffentlicht = {"adresse": adresse, "schluessel": schluessel, "quelle": antwort.get("quelle"),
                           "pfad": struktur["pfad"], "vorschlaege": antwort["vorschlaege"]}
        self.nachrichten.put(("web_fertig", (veroeffentlicht, status)))

    # ------------------------------------------------------------------------
    # Ablageregeln aus anderen Quellen übernehmen
    # ------------------------------------------------------------------------

    def regeln_anbieten(self, v: dict, status: str):
        """Nach dem Veröffentlichen: je nach Einstellung fragen, automatisch kopieren oder nichts tun."""
        einstellungen = web.einstellungen_laden()
        schluessel = web.merk_schluessel(v["adresse"], v["quelle"])
        art, vorschlag = web.entscheidung(
            v["vorschlaege"] if v["quelle"] else [], einstellungen["modus"], einstellungen["gemerkt"].get(schluessel))
        if art == "kopie":
            self.regeln_uebernehmen(v, vorschlag, "kopie", status)
        elif art == "fragen":
            self.status.set(f"{status} Es gibt passende Ablageregeln aus einer anderen Quelle.")
            self.regeln_fragen(v, status, einstellungen, schluessel)
        else:
            self.web_abschliessen(v["adresse"], status)

    def regeln_fragen(self, v: dict, status: str, einstellungen: dict, merk_schluessel: str):
        dialog = tk.Toplevel(self)
        dialog.title("Ablageregeln übernehmen?")
        dialog.transient(self)
        dialog.resizable(True, False)   # breiter ziehen zeigt lange Ordnerpfade ganz
        dialog.grab_set()
        dialog.columnconfigure(0, weight=1)
        rahmen = ttk.Frame(dialog, padding=18)
        rahmen.grid(sticky="nsew")
        rahmen.columnconfigure(0, weight=1)

        vorschlaege = v["vorschlaege"]
        ttk.Label(
            rahmen, wraplength=460, justify="left",
            text=f"{v['pfad']} ist veröffentlicht. Für einige Ordner darin gibt es schon Ablageregeln "
                 "aus einer anderen Quelle. Welche sollen übernommen werden?",
        ).grid(row=0, column=0, sticky="w")

        quelle = tk.IntVar(master=dialog, value=0)
        liste = ttk.Frame(rahmen)
        liste.grid(row=1, column=0, sticky="ew", pady=(10, 4))
        for i, vorschlag in enumerate(vorschlaege):
            ttk.Radiobutton(liste, variable=quelle, value=i, text=web.quellen_zeile(vorschlag)).grid(
                row=i, column=0, sticky="w", pady=1)

        # Welcher Ordner welche Regel bekäme, damit niemand blind übernehmen muss
        vorschau = ttk.LabelFrame(rahmen, text="Diese Ordner bekommen eine Regel", padding=(8, 4, 8, 6))
        vorschau.grid(row=2, column=0, sticky="ew", pady=(6, 0))
        vorschau.columnconfigure(0, weight=1)
        tabelle = ttk.Treeview(vorschau, columns=("ordner", "regel"), show="headings", height=6, selectmode="none")
        tabelle.heading("ordner", text="Ordner", anchor="w")
        tabelle.heading("regel", text="Regel", anchor="w")
        tabelle.column("ordner", width=250, anchor="w")
        tabelle.column("regel", width=330, anchor="w")
        rollen = ttk.Scrollbar(vorschau, orient="vertical", command=tabelle.yview)
        tabelle.configure(yscrollcommand=rollen.set)
        tabelle.grid(row=0, column=0, sticky="ew")
        rollen.grid(row=0, column=1, sticky="ns")
        weitere = ttk.Label(vorschau, style="Hinweis.TLabel")
        weitere.grid(row=1, column=0, columnspan=2, sticky="w", pady=(4, 0))

        art = tk.StringVar(master=dialog, value="kopie")
        arten = ttk.LabelFrame(rahmen, text="Wie?", padding=(10, 4, 10, 6))
        arten.grid(row=3, column=0, sticky="ew", pady=(8, 0))
        for zeile, (wert, text) in enumerate((
            ("kopie", "Einmalig kopieren – füllt nur leere Ordner, danach getrennt pflegen"),
            ("verknuepfen", "Dauerhaft verknüpfen – beide zeigen immer dieselben Regeln"),
            ("nichts", "Nichts übernehmen"),
        )):
            ttk.Radiobutton(arten, variable=art, value=wert, text=text).grid(row=zeile, column=0, sticky="w", pady=1)

        ttk.Label(
            rahmen, style="Hinweis.TLabel", wraplength=460, justify="left",
            text="Vorhandene Regeln werden nicht überschrieben und nichts wird gelöscht. Jede Übernahme steht "
                 "im Versionsverlauf und lässt sich in der Webansicht unter „Quellen“ rückgängig machen.",
        ).grid(row=4, column=0, sticky="w", pady=(10, 0))

        merken = tk.BooleanVar(master=dialog, value=False)
        merken_knopf = ttk.Checkbutton(
            rahmen, variable=merken, text="Für diesen Ordner merken und nicht mehr fragen")
        merken_knopf.grid(row=5, column=0, sticky="w", pady=(10, 0))

        aktionen = ttk.Frame(rahmen)
        aktionen.grid(row=6, column=0, sticky="e", pady=(14, 0))
        ok = ttk.Button(aktionen, style="Haupt.TButton")

        def aktualisieren(*_):
            wahl = art.get()
            # Eine Verknüpfung bleibt ohnehin bestehen, merken gilt nur für Kopie oder „nichts“
            merken_knopf.configure(state="disabled" if wahl == "verknuepfen" else "normal")
            vorschlag = vorschlaege[quelle.get()]
            zeilen, rest = web.vorschau(vorschlag, v["pfad"])
            tabelle.delete(*tabelle.get_children())
            for zeile in zeilen:
                tabelle.insert("", "end", values=zeile)
            weitere.configure(text=f"… und {zahl(rest)} weitere Ordner")
            for teil, zeigen in ((vorschau, zeilen), (weitere, rest)):
                teil.grid() if zeigen else teil.grid_remove()
            ok.configure(text={
                "kopie": f"{zahl(vorschlag['fuellbar'])} Regeln übernehmen",
                "verknuepfen": "Verknüpfen",
                "nichts": "Ohne Regeln fertig",
            }[wahl])

        def spaeter():
            dialog.destroy()
            self.web_abschliessen(v["adresse"], status)

        def bestaetigen(_event=None):
            wahl, vorschlag = art.get(), vorschlaege[quelle.get()]
            if merken.get() and wahl != "verknuepfen":
                einstellungen["gemerkt"][merk_schluessel] = {"von": vorschlag["quelle"] if wahl == "kopie" else None}
                web.einstellungen_speichern(einstellungen)
            dialog.destroy()
            if wahl == "nichts":
                self.web_abschliessen(v["adresse"], status)
            else:
                self.regeln_uebernehmen(v, vorschlag, wahl, status)
            return "break"

        art.trace_add("write", aktualisieren)
        quelle.trace_add("write", aktualisieren)
        aktualisieren()
        ok.configure(command=bestaetigen)
        ttk.Button(aktionen, text="Später entscheiden", command=spaeter).grid(row=0, column=0, padx=(0, 8))
        ok.grid(row=0, column=1)
        dialog.protocol("WM_DELETE_WINDOW", spaeter)
        dialog.bind("<Return>", bestaetigen)
        dialog.bind("<Escape>", lambda _: spaeter())
        ok.focus_set()

    def regeln_uebernehmen(self, v: dict, vorschlag: dict, art: str, status: str):
        name = web.quellen_name(vorschlag)
        self.status.set(f"Übernehme Ablageregeln aus {name} …")

        def arbeiten():
            try:
                ergebnis = web.uebernehmen(v["adresse"], v["schluessel"], vorschlag["quelle"], v["quelle"], art)
            except ValueError as fehler:
                self.nachrichten.put(("regeln_fehler", (v["adresse"], f"{status} Regeln nicht übernommen.",
                                                        f"Die Ablageregeln wurden nicht übernommen:\n{fehler}")))
                return
            if art == "verknuepfen":
                text = f"Veröffentlicht und mit {name} verknüpft. Beide zeigen jetzt dieselben Ablageregeln."
            else:
                text = f"Veröffentlicht. {ergebnis.get('anzahl', 0)} Ablageregeln aus {name} übernommen."
            self.nachrichten.put(("regeln_fertig", (v["adresse"], text)))

        threading.Thread(target=arbeiten, daemon=True).start()
        self.after(100, self.nachrichten_holen)

    def web_abschliessen(self, adresse: str, status: str):
        self.arbeit_beendet(True)
        self.status.set(status)
        webbrowser.open(adresse)

    def arbeiten(self, teile: list):
        """Läuft im Hintergrund, damit das Fenster bedienbar bleibt."""
        def melde(text: str):
            text = " ".join(text.split())
            if not text.startswith("..."):   # den Zähler zeigt fortschritt_zeigen genauer
                self.nachrichten.put(("status", text))

        try:
            cfg = kern.einstellungen(teile)
            self.nachrichten.put(("fertig", kern.erstelle(cfg, melde, self.fortschritt_melden, self.abbruch)))
        except kern.Abgebrochen:
            self.nachrichten.put(("abgebrochen", "Abgebrochen. Es wurde nichts erstellt."))
        except kern.OrganigrammFehler as fehler:
            self.nachrichten.put(("fehler", str(fehler)))
        except OSError as fehler:
            self.nachrichten.put(("fehler", f"Die Ergebnisse konnten nicht gespeichert werden:\n{fehler}"))
        except (Exception, SystemExit) as fehler:
            self.nachrichten.put(("fehler", f"Unerwarteter Fehler:\n{fehler}"))

    def nachrichten_holen(self):
        try:
            while True:
                art, inhalt = self.nachrichten.get_nowait()
                if art == "status":
                    self.status.set(inhalt)
                elif art == "fortschritt":
                    self.fortschritt_zeigen(*inhalt)
                elif art == "abgebrochen":
                    self.abgebrochen(inhalt)
                    return
                elif art == "fertig":
                    self.fertig(inhalt)
                    return
                elif art == "web_fertig":
                    self.regeln_anbieten(*inhalt)
                    return
                elif art == "regeln_fertig":
                    self.web_abschliessen(*inhalt)
                    return
                elif art == "regeln_fehler":
                    adresse, status, text = inhalt
                    self.web_abschliessen(adresse, status)
                    messagebox.showwarning(TITEL, text, parent=self)
                    return
                elif art == "web_fehler":
                    self.gescheitert(inhalt, "Veröffentlichen fehlgeschlagen.")
                    return
                else:
                    self.gescheitert(inhalt)
                    return
        except queue.Empty:
            pass
        self.after(100, self.nachrichten_holen)

    def arbeit_beendet(self, geklappt: bool):
        self.laeuft = False
        self.balken.stop()
        self.balken.configure(mode="determinate", value=100 if geklappt else 0)
        self.knopf_start.configure(state="normal")
        self.knopf_web.configure(state="normal")
        self.knopf_abbrechen.grid_remove()

    def fertig(self, e: kern.Ergebnis):
        self.arbeit_beendet(True)
        self.ergebnis = e
        self.menue_ergebnis.delete(0, "end")
        for text, datei in (("PDF", e.pdf_datei), ("Excel-Tabelle", e.xlsx_datei), ("Word-Tabelle", e.docx_datei),
                            ("HTML im Browser", e.html_datei), ("Text", e.txt_datei)):
            if datei:
                self.menue_ergebnis.add_command(label=text, command=lambda datei=datei: kern.oeffne(datei))
        self.knopf_ergebnis.configure(state="normal")
        self.knopf_ziel.configure(state="normal")
        umfang = f"{e.gesamt} Ordner gelesen, {e.aufgefuehrt} davon einzeln aufgeführt"
        tabellen = " und ".join(name for name, datei in (("Excel", e.xlsx_datei), ("Word", e.docx_datei)) if datei)
        if tabellen:
            umfang += f". Dazu die Tabelle für {tabellen} mit allen Ordnern"
        ort = f"Gespeichert in: {e.ausgabe}"
        if e.pdf_datei:
            self.status.set(f"Fertig: {e.pdf_datei.name} ({kern.seiten_text(e)}). {umfang}.\n{ort}")
            kern.oeffne(e.pdf_datei)
        else:
            self.status.set(f"Fertig, aber ohne PDF: {e.html_datei.name}. {umfang}.\n{ort}")
            messagebox.showwarning(
                TITEL,
                f"Das PDF konnte nicht erstellt werden: {e.pdf_meldung}\n\n"
                "Die HTML-Datei wird jetzt geöffnet. Daraus geht es von Hand:\n"
                "Strg+P drücken und „Als PDF speichern“ wählen.",
                parent=self,
            )
            kern.oeffne(e.html_datei)

    def gescheitert(self, text: str, status="Nicht erstellt."):
        self.arbeit_beendet(False)
        self.status.set(status)
        messagebox.showerror(TITEL, text, parent=self)

    def ergebnis_waehlen(self):
        """Klappt unter dem Knopf die erstellten Dateien zur Auswahl auf: PDF, Excel, Word ..."""
        knopf = self.knopf_ergebnis
        self.menue_ergebnis.tk_popup(knopf.winfo_rootx(), knopf.winfo_rooty() + knopf.winfo_height())

    def ziel_oeffnen(self):
        if self.ergebnis:
            kern.oeffne(self.ergebnis.ausgabe)

    def quellcode_oeffnen(self):
        webbrowser.open(QUELLCODE_URL)

    def schliessen(self):
        if self.laeuft and not messagebox.askyesno(
            TITEL, "Die Verarbeitung läuft noch. Trotzdem schließen?", parent=self,
        ):
            return
        # Sonst würden die Lese-Threads noch wartende Ordner abarbeiten, bevor das Programm endet
        self.abbruch.set()
        self.destroy()


def ohne_fenster(teile: list) -> int:
    """Für geplante Aufgaben: Organigramm.exe --ohne-fenster "D:\\Ordner" --ausgabe "D:\\Ziel"
    Exit-Code: 0 = alles erstellt, 1 = Ordner oder Ziel nicht nutzbar, 3 = ohne PDF."""
    cfg = kern.einstellungen(teile)
    cfg.ausgabe = cfg.ausgabe or str(kern.desktop_ordner())
    try:
        e = kern.erstelle(cfg, melde=lambda _: None)
    except (kern.OrganigrammFehler, OSError):
        return 1
    return 0 if e.pdf_datei or not cfg.pdf else 3


def main() -> int:
    if "--ohne-fenster" in sys.argv[1:]:
        return ohne_fenster([a for a in sys.argv[1:] if a != "--ohne-fenster"])
    if kern.IST_WINDOWS:
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)   # sonst wirkt das Fenster verschwommen
        except (AttributeError, OSError):
            pass
    Fenster().mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main())
