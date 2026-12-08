#!/usr/bin/env python3
# -*- coding: utf-8 -*-
r"""
Ordner-Organigramm v2
=====================

Macht aus einer Ordnerstruktur ein übersichtliches Organigramm zum Verschicken.
Gezeigt werden nur Ordner, keine Dateien und keine Bilder.

Neu in v2, damit auch tiefe Strukturen übersichtlich bleiben:
  - Ordner mit vielen Unterordnern werden gekürzt ("+ 73 weitere").
    In der HTML-Datei lässt sich der Rest per Klick aufklappen.
  - Immer gleich aufgebaute Ordner werden zusammengefasst: Statt 25-mal dieselben
    7 Unterordner steht am Ordner nur ein Buchstabe, der Aufbau einmal darunter.
  - Große Hauptordner werden breiter und nutzen mehrere Spalten.
  - Das PDF wird wenn möglich auf eine Seite eingepasst.

Ergebnis (landet im selben Ordner wie dieses Skript):
  PDF   zum Anhängen an eine Mail oder zum Ausdrucken
  HTML  öffnet in jedem Browser, gleiche Ansicht wie das PDF
  TXT   einfacher Textbaum, z. B. direkt in den Mailtext kopieren
  XLSX  Tabelle für Excel: alle Ordner bis zur gewählten Tiefe, ungekürzt
  DOCX  dieselbe Tabelle für Word, zum Austeilen oder Weiterbearbeiten

Voraussetzungen
  Python 3.8 oder neuer, keine Zusatzpakete nötig.
  Das PDF wird über Microsoft Edge erzeugt (ist bei Windows 10/11 dabei).

Starten
  Doppelklick auf diese Datei (dafür unten bei ORDNER den Ordner eintragen)
  oder in der Eingabeaufforderung:
      py ordner_organigramm_v2.py "D:\Ordner"
      py ordner_organigramm_v2.py "D:\Ordner" --tiefe 2
      py ordner_organigramm_v2.py "D:\Ordner" --max 0   (nichts kürzen, alles auflisten)
      py ordner_organigramm_v2.py "D:\Ordner" --kein-word   (ohne Word-Tabelle, --kein-excel ebenso)
      py ordner_organigramm_v2.py "D:\Ordner" --eigene-spalte "Zuständig"   (leere Spalte zum Eintragen)
      py ordner_organigramm_v2.py -h                    (zeigt alle Optionen)
"""

from __future__ import annotations

import argparse
import collections
import ctypes
import datetime as dt
import fnmatch
import hashlib
import html
import io
import math
import os
import queue
import re
import shutil
import stat
import string
import subprocess
import sys
import tempfile
import threading
import time
import zipfile
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from pathlib import Path

# ============================================================================
# EINSTELLUNGEN  (hier anpassen, danach einfach per Doppelklick starten)
# ============================================================================

# Welcher Ordner soll dargestellt werden? Leer = beim Start angeben.
# Beispiel: ORDNER = r"D:\Ablage"
ORDNER = ""

# Überschrift. Leer lassen = "Ordnerstruktur <Ordnername>"
TITEL = ""

# Optionale Zeile unter der Überschrift, z. B. "Neue Ablage, gültig ab 01.11.2026"
UNTERTITEL = ""

# Wie viele Ebenen unterhalb des Hauptordners gezeigt werden:
#   0 = alle Ebenen, also die komplette Struktur
#   1 = nur die Hauptordner, 2 = plus deren Unterordner, 3 = noch eine Ebene tiefer ...
# Bei einer Begrenzung wird alles darunter nur als kleine Zahl angedeutet (z. B. "+5").
MAX_TIEFE = 4

# Höchstens so viele Unterordner pro Ordner auflisten (0 = alle).
# Der Rest erscheint dann als "+ 73 weitere".
MAX_PRO_ORDNER = 6

# Direkt unter einem Hauptordner darf es etwas mehr sein (0 = alle).
MAX_UNTER_HAUPTORDNER = 12

# Immer gleich aufgebaute Ordner zusammenfassen? (True / False)
GLEICHE_ZUSAMMENFASSEN = True

# Wie viele Spalten die Seite hat. Große Hauptordner belegen mehrere davon.
# Für A4 quer passen 6 gut, für A4 hoch eher 4.
MAX_SPALTEN = 6

# Anzahl der Dateien je Ordner klein mit anzeigen? (True / False)
DATEIEN_ZAEHLEN = False

# Den vollständigen Pfad oben im Dokument anzeigen? (True / False)
PFAD_ANZEIGEN = True

# Papierformat für das PDF: "A4 landscape" (quer), "A4 portrait" (hoch), "A3 landscape"
PAPIER = "A4 landscape"

# Wohin die Ergebnisse geschrieben werden. Leer = Ordner, in dem dieses Skript liegt.
AUSGABE_ORDNER = ""

# PDF erzeugen und am Ende automatisch öffnen? (True / False)
PDF_ERSTELLEN = True
PDF_OEFFNEN = True

# Zusätzlich eine Tabelle für Excel und für Word erzeugen? (True / False)
# Die Tabelle listet alle Ordner bis MAX_TIEFE auf. Gekürzt wird dort nichts.
EXCEL_ERSTELLEN = True
WORD_ERSTELLEN = True

# Leere Spalte rechts an die Tabelle anhängen, in die sich z. B. Mitarbeiter eintragen.
# Der Text ist die Überschrift der Spalte. Leer = keine. Mehrere mit Semikolon trennen.
# Beispiel: EIGENE_SPALTE = "Zuständig"   oder   EIGENE_SPALTE = "Zuständig; Vertretung"
EIGENE_SPALTE = ""

# Ordner mit diesen Namen werden übersprungen (Groß-/Kleinschreibung egal, * und ? erlaubt).
IGNORIEREN = [
    "$RECYCLE.BIN",
    "System Volume Information",
    "#recycle",          # Papierkorb auf Synology-NAS
    "@eaDir",            # Vorschaubilder auf Synology-NAS
    "__pycache__",
    ".*",                # Ordner, die mit einem Punkt beginnen
]

# Versteckte Ordner und Systemordner überspringen? (True / False)
VERSTECKTE_IGNORIEREN = True

# ============================================================================
# Ab hier muss nichts mehr angepasst werden.
# ============================================================================

IST_WINDOWS = os.name == "nt"
VERSTECKT = stat.FILE_ATTRIBUTE_HIDDEN | stat.FILE_ATTRIBUTE_SYSTEM
VERKNUEPFUNG = stat.FILE_ATTRIBUTE_REPARSE_POINT

# So viele Ordner werden gleichzeitig gelesen. Auf Netzlaufwerken wartet jeder
# Ordner vor allem auf den Server, parallel geht das um ein Vielfaches schneller.
GLEICHZEITIG_LESEN = 16

# Akzentfarben für die Hauptordner (werden der Reihe nach vergeben)
FARBEN = [
    "#2f6fdb", "#0f9488", "#d4800f", "#7c4ddb", "#d14343",
    "#3f8f45", "#c2417f", "#5b6b7c", "#0e8fb0", "#9a7417",
]

# Fehlen nur so wenige Ordner, werden sie trotzdem gezeigt. "+ 1 weiterer" bräuchte
# genauso viel Platz wie der Ordner selbst.
PUFFER = 2

# Ab wann ein Aufbau als wiederkehrend gilt: mindestens so viele Unterordner ...
MUSTER_MIN_UNTERORDNER = 3
# ... und mindestens so oft in der Struktur.
MUSTER_MIN_ANZAHL = 3

# Schätzwerte für die Aufteilung der Seite
MM_PRO_ZEICHEN = 1.65
MM_PRO_ZEILE = 4.0
MIN_SPALTE_MM = 30
REIHEN_ABSTAND = 2      # in Zeilen

# So weit wird das PDF notfalls verkleinert, damit es auf eine Seite passt
ZOOM_STUFEN = (1.0, 0.94, 0.88, 0.82, 0.76, 0.7)


@dataclass(eq=False)
class Ordner:
    name: str
    kinder: list = field(default_factory=list)
    versteckt: list = field(default_factory=list)   # gekürzt, nur in der HTML aufklappbar
    tiefer: int = 0            # Unterordner unterhalb von MAX_TIEFE
    dateien: int = 0
    fehler: str = ""
    verknuepfung: bool = False
    muster: str = ""           # Buchstabe, wenn der Ordner einen wiederkehrenden Aufbau hat


# ----------------------------------------------------------------------------
# Ordner einlesen
# ----------------------------------------------------------------------------

def natuerlich(name: str):
    """Sortiert wie der Explorer: "2 ..." kommt vor "10 ..."."""
    teile = re.split(r"(\d+)", name)
    return [int(t) if i % 2 else t.casefold() for i, t in enumerate(teile)]


def langer_pfad(pfad: str) -> str:
    """Erlaubt unter Windows auch Pfade mit mehr als 260 Zeichen."""
    if IST_WINDOWS and len(pfad) >= 240 and not pfad.startswith("\\\\?\\"):
        if pfad.startswith("\\\\"):
            return "\\\\?\\UNC\\" + pfad[2:]
        return "\\\\?\\" + pfad
    return pfad


def attribute(eintrag) -> int:
    try:
        return getattr(eintrag.stat(follow_symlinks=False), "st_file_attributes", 0)
    except OSError:
        return 0


class Abgebrochen(Exception):
    """Das Einlesen wurde auf Wunsch abgebrochen."""


class Leser:
    def __init__(self, cfg, melde=print, fortschritt=None, abbruch=None):
        """fortschritt(anzahl, fertig) bekommt etwa fünfmal pro Sekunde den Zwischenstand.
        Ist abbruch (threading.Event) gesetzt, endet lies() mit Abgebrochen."""
        self.cfg = cfg
        self.melde = melde
        self.fortschritt = fortschritt
        self.abbruch = abbruch
        self.muster = [m.casefold() for m in cfg.ignorieren]
        self.anzahl = 0

    def ueberspringen(self, eintrag) -> bool:
        name = eintrag.name.casefold()
        if any(fnmatch.fnmatchcase(name, m) for m in self.muster):
            return True
        return bool(self.cfg.versteckte_ignorieren and attribute(eintrag) & VERSTECKT)

    def inhalt(self, pfad: str):
        """Liefert (Unterordner, Anzahl Dateien, Fehlertext)."""
        ordner, dateien = [], 0
        try:
            with os.scandir(langer_pfad(pfad)) as eintraege:
                for e in eintraege:
                    try:
                        if e.is_dir(follow_symlinks=False):
                            if not self.ueberspringen(e):
                                ordner.append(e)
                        elif e.is_file(follow_symlinks=False):
                            if not (self.cfg.versteckte_ignorieren and attribute(e) & VERSTECKT):
                                dateien += 1
                    except OSError:
                        continue
        except PermissionError:
            return [], 0, "kein Zugriff"
        except OSError:
            return [], 0, "nicht lesbar"
        ordner.sort(key=lambda e: natuerlich(e.name))
        return ordner, dateien, ""

    def lies(self, pfad: str, name: str) -> Ordner:
        """Liest den Baum mit mehreren Threads. Reihenfolge und Inhalt bleiben wie beim
        Lesen nacheinander, weil jeder Ordner seine Kinder vorab sortiert anlegt."""
        wurzel = Ordner(name=name)
        fertig = queue.SimpleQueue()
        stopp = threading.Event()

        def gestoppt():
            return stopp.is_set() or (self.abbruch is not None and self.abbruch.is_set())

        def auftrag(knoten, pfad, ebene):
            # Nach einem Abbruch oder Fehler nicht mehr ins Netz gehen. Wartende Aufträge sind
            # so sofort erledigt, auch wenn das Programm gerade beendet wird.
            if gestoppt():
                fertig.put((knoten, ebene, None, Abgebrochen()))
                return
            try:
                fertig.put((knoten, ebene, self.inhalt(pfad), None))
            except BaseException as fehler:  # nicht im Thread verlieren, sonst wartet lies() ewig
                fertig.put((knoten, ebene, None, fehler))

        pool = ThreadPoolExecutor(max_workers=GLEICHZEITIG_LESEN, thread_name_prefix="ordner-lesen")
        gemeldet = time.monotonic()
        try:
            pool.submit(auftrag, wurzel, pfad, 0)
            offen = 1
            while offen:
                knoten, ebene, inhalt, fehler = fertig.get()
                offen -= 1
                if fehler is not None:
                    raise fehler
                if gestoppt():
                    raise Abgebrochen()
                unterordner, knoten.dateien, knoten.fehler = inhalt
                self.anzahl += 1
                if self.anzahl % 250 == 0:
                    self.melde(f"  ... {self.anzahl} Ordner gelesen")
                if self.fortschritt and time.monotonic() - gemeldet >= 0.2:
                    gemeldet = time.monotonic()
                    self.fortschritt(self.anzahl, False)

                if self.cfg.tiefe and ebene >= self.cfg.tiefe:
                    knoten.tiefer = len(unterordner)
                    continue

                for e in unterordner:
                    if attribute(e) & VERKNUEPFUNG:
                        # Verknüpfte Ordner (Junctions) nur nennen, nicht hineingehen
                        knoten.kinder.append(Ordner(name=e.name, verknuepfung=True))
                    else:
                        kind = Ordner(name=e.name)
                        knoten.kinder.append(kind)
                        pool.submit(auftrag, kind, e.path, ebene + 1)
                        offen += 1
        finally:
            stopp.set()
            pool.shutdown(cancel_futures=True)
        if self.fortschritt:
            self.fortschritt(self.anzahl, True)
        return wurzel


def anzahl_ordner(k: Ordner) -> int:
    return sum(1 + anzahl_ordner(c) for c in k.kinder + k.versteckt)


def struktur_lesen(pfad: str, tiefe: int, melde=print, fortschritt=None, abbruch=None) -> dict:
    """Liest den ungekürzten Ordnerbaum für die Webansicht."""
    def als_daten(ordner):
        daten = {"name": ordner.name, "kinder": [als_daten(kind) for kind in ordner.kinder]}
        if ordner.tiefer:
            daten["tiefer"] = ordner.tiefer
        if ordner.fehler or ordner.verknuepfung:
            daten["hinweis"] = ordner.fehler or "Verknüpfung"
        return daten

    wurzel = os.path.abspath(os.path.expandvars(os.path.expanduser(pfad)))
    cfg = einstellungen(["--tiefe", str(tiefe), "--", wurzel])
    baum = Leser(cfg, melde, fortschritt, abbruch).lies(wurzel, os.path.basename(wurzel.rstrip("\\/")) or wurzel)
    if baum.fehler:
        raise ValueError(f"{wurzel}: {baum.fehler}")
    return {
        "version": 1,
        "quelle": hashlib.sha256(os.path.normcase(wurzel).encode("utf-8")).hexdigest(),
        "pfad": wurzel,
        "stand": dt.date.today().isoformat(),
        "tiefe": cfg.tiefe,
        "baum": als_daten(baum),
    }


def aufgefuehrt(k: Ordner) -> int:
    """Wie viele Ordner tatsächlich einzeln zu sehen sind."""
    return 0 if k.muster else sum(1 + aufgefuehrt(c) for c in k.kinder)


def irgendwo(k: Ordner, merkmal) -> bool:
    if merkmal(k):
        return True
    return not k.muster and any(irgendwo(c, merkmal) for c in k.kinder)


def weitere(n: int, wort: str = "") -> str:
    """"1 weiterer" / "5 weitere", optional mit Wort dahinter."""
    text = f"{n} weiterer" if n == 1 else f"{n} weitere"
    return f"{text} {wort}" if wort else text


def dateien_text(n: int) -> str:
    return f"{n} Datei" if n == 1 else f"{n} Dateien"


# ----------------------------------------------------------------------------
# Struktur vereinfachen
# ----------------------------------------------------------------------------

def finde_muster(baum: Ordner) -> dict:
    """Sucht Ordner, die immer wieder genau dieselben Unterordner haben, und markiert sie.
    Liefert {Buchstabe: Namen der Unterordner}. Hauptordner bleiben immer sichtbar."""
    def aufbau_von(k):
        return tuple(c.name.casefold() for c in k.kinder)

    haeufigkeit = collections.Counter()

    def zaehlen(k):
        if len(k.kinder) >= MUSTER_MIN_UNTERORDNER:
            haeufigkeit[aufbau_von(k)] += 1
        for c in k.kinder:
            zaehlen(c)

    muster, vergeben = {}, {}

    def markieren(k):
        aufbau = aufbau_von(k)
        if len(k.kinder) >= MUSTER_MIN_UNTERORDNER and haeufigkeit[aufbau] >= MUSTER_MIN_ANZAHL:
            if aufbau not in vergeben:
                vergeben[aufbau] = string.ascii_uppercase[len(muster) % 26]
                muster[vergeben[aufbau]] = [c.name for c in k.kinder]
            k.muster = vergeben[aufbau]
        else:
            for c in k.kinder:
                markieren(c)

    for haupt in baum.kinder:
        for c in haupt.kinder:
            zaehlen(c)
    for haupt in baum.kinder:
        for c in haupt.kinder:
            markieren(c)
    return muster


def auswahl(kinder: list, n: int) -> list:
    """Die ersten n Ordner. Haben nur ganz wenige überhaupt eigene Unterordner
    (z. B. ein einziger von 170), bleiben diese auf jeden Fall dabei."""
    besondere = [c for c in kinder if c.kinder or c.tiefer]
    if not 0 < len(besondere) <= 2:
        return kinder[:n]
    rest = [c for c in kinder if not (c.kinder or c.tiefer)]
    behalten = set(besondere + rest[:max(0, n - len(besondere))])
    return [c for c in kinder if c in behalten]


def kuerzen(k: Ordner, cfg, ebene: int = 0):
    """Begrenzt die Unterordner je Ordner. Ebene 0 ist die Wurzel, ihre Unterordner
    sind die Hauptordner und werden nie gekürzt."""
    if k.muster:
        return
    grenze = cfg.max_unter_haupt if ebene == 1 else cfg.max_pro_ordner
    if ebene >= 1 and grenze > 0 and len(k.kinder) > grenze + PUFFER:
        behalten = set(auswahl(k.kinder, grenze))
        k.versteckt = [c for c in k.kinder if c not in behalten]
        k.kinder = [c for c in k.kinder if c in behalten]
    for c in k.kinder + k.versteckt:
        kuerzen(c, cfg, ebene + 1)


def muster_in(k: Ordner) -> set:
    """Welche Buchstaben in einer Karte zu sehen sind."""
    if k.muster:
        return {k.muster}
    gefunden = set()
    for c in k.kinder:
        gefunden |= muster_in(c)
    return gefunden


# ----------------------------------------------------------------------------
# Seite aufteilen
# ----------------------------------------------------------------------------

def seite_mm(papier: str):
    """Bedruckbare Fläche als (Breite, Höhe) in mm."""
    p = papier.casefold()
    lang, kurz = (420, 297) if "a3" in p else (297, 210)
    breite, hoehe = (kurz, lang) if "portrait" in p or "hoch" in p else (lang, kurz)
    return breite - 22, hoehe - 20


def umbruch(text: str, zeichen: int) -> int:
    """Ungefähre Anzahl Zeilen für einen Namen in einer Spalte mit so vielen Zeichen."""
    return 1 + len(text) // max(zeichen, 8)


def zeilen_liste(k: Ordner, zeichen: int) -> int:
    if k.muster:
        return 0
    n = sum(umbruch(c.name, zeichen) + zeilen_liste(c, zeichen - 3) for c in k.kinder)
    return n + (1 if k.versteckt else 0)


def hoehe_in_spalten(bloecke: list, spalten: int) -> int:
    """Kleinste Höhe, mit der die Blöcke der Reihe nach in die Spalten passen."""
    h = max(max(bloecke), math.ceil(sum(bloecke) / spalten))
    while True:
        benutzt, belegt = 1, 0
        for b in bloecke:
            if belegt + b > h:
                benutzt, belegt = benutzt + 1, 0
            belegt += b
        if benutzt <= spalten:
            return h
        h += 1


def laengstes_wort(k: Ordner) -> int:
    if k.muster:
        return 0
    return max((max(max(map(len, c.name.split()), default=0), laengstes_wort(c)) for c in k.kinder), default=0)


def messe_karte(k: Ordner, breite_mm: float, cfg):
    """Schätzt für eine Kartenbreite: (Höhe in Zeilen, Anzahl innerer Spalten)."""
    zeichen = int(breite_mm / MM_PRO_ZEICHEN)
    kopf = umbruch(k.name, zeichen - 6)
    if not (k.kinder or k.versteckt):
        return kopf, 1
    beste = None
    wort = laengstes_wort(k)
    for innen in range(1, max(1, int(breite_mm // MIN_SPALTE_MM)) + 1):
        z = int(((breite_mm - 6 - (innen - 1) * 3.7) / innen - 3.5) / MM_PRO_ZEICHEN)
        bloecke = [umbruch(c.name, z) + zeilen_liste(c, z - 2) for c in k.kinder]
        if k.versteckt:
            bloecke.append(1)
        # Keine Spalten, in denen Wörter mitten durchbrochen würden
        if innen > len(bloecke) or (innen > 1 and wort > z - 1):
            break
        h = hoehe_in_spalten(bloecke, innen)
        if beste is None or h < beste[0]:
            beste = (h, innen)
    legende = sum(umbruch(legende_text(b, cfg), zeichen) for b in muster_in(k))
    return kopf + beste[0] + legende + 1, beste[1]


def plane_karten(baum: Ordner, cfg, zoom: float = 1.0):
    """Verteilt die Hauptordner in Reihen, die Reihenfolge bleibt erhalten. Probiert
    verschiedene Zielhöhen aus und nimmt die Aufteilung, die insgesamt am flachsten ist.
    Kleinere Schrift (zoom) heißt: Es passt mehr in jede Spalte.
    Liefert ([[(Karte, Breite in Spalten, innere Spalten), ...], ...], Gesamthöhe)."""
    breite = seite_mm(cfg.papier)[0] / zoom
    spalte = breite / cfg.spalten
    gemerkt = {}

    def mass(k, s):
        schluessel = (id(k), s)
        if schluessel not in gemerkt:
            gemerkt[schluessel] = messe_karte(k, s * spalte, cfg)
        return gemerkt[schluessel]

    beste = None
    for ziel in range(3, 121):
        reihen, reihe, frei = [], [], cfg.spalten
        for k in baum.kinder:
            s = next((s for s in range(1, cfg.spalten + 1) if mass(k, s)[0] <= ziel), cfg.spalten)
            if s > frei:
                reihen.append(reihe)
                reihe, frei = [], cfg.spalten
            reihe.append([k, s])
            frei -= s
        reihen.append(reihe)

        # Freie Spalten bekommt die höchste Karte, solange sie dadurch flacher wird
        for r in reihen:
            frei = cfg.spalten - sum(s for _, s in r)
            while frei > 0:
                groesste = max(r, key=lambda e: mass(e[0], e[1])[0])
                jetzt = mass(groesste[0], groesste[1])[0]
                if jetzt <= 6 or mass(groesste[0], groesste[1] + 1)[0] >= jetzt:
                    break
                groesste[1] += 1
                frei -= 1

        gesamt = sum(max(mass(k, s)[0] for k, s in r) for r in reihen)
        gesamt += REIHEN_ABSTAND * (len(reihen) - 1)
        if beste is None or gesamt <= beste[1]:
            beste = ([[(k, s, mass(k, s)[1]) for k, s in r] for r in reihen], gesamt)
    return beste


def zeilen_pro_seite(papier: str) -> int:
    """Wie viele Listenzeilen ungefähr unter den Kopf einer Seite passen."""
    return int((seite_mm(papier)[1] - 45) / MM_PRO_ZEILE)


# ----------------------------------------------------------------------------
# HTML / PDF
# ----------------------------------------------------------------------------

CSS = """
:root {
  --text: #1c2632;
  --text2: #4a5866;
  --text3: #7a8693;
  --linie: #9fabb7;
  --rand: #d8dee5;
  --zweig: #c4ccd5;
  --h: 13px;
  --t: 14px;
}
* { box-sizing: border-box; }
html { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
body {
  margin: 0 auto; padding: 28px 32px 32px; max-width: 1500px;
  font-family: "Segoe UI", "Helvetica Neue", Arial, sans-serif;
  font-size: 9.5pt; color: var(--text); background: #fff;
}
@page { size: __PAPIER__; margin: 10mm 11mm; }
@media print { body { padding: 0; max-width: none; zoom: __ZOOM__; } }

.kopf {
  display: flex; justify-content: space-between; align-items: flex-end; gap: 24px;
  padding-bottom: 7px; margin-bottom: 14px; border-bottom: 2px solid var(--text);
}
.kopf h1 { margin: 0; font-size: 17pt; line-height: 1.15; font-weight: 700; }
.kopf .unter { margin: 3px 0 0; font-size: 10pt; color: var(--text2); }
.kopf .pfad { margin: 4px 0 0; font: 8pt Consolas, "Cascadia Mono", monospace; color: var(--text3); overflow-wrap: anywhere; }
.kopf .meta { text-align: right; font-size: 8.5pt; line-height: 1.55; color: var(--text2); white-space: nowrap; }
.kopf .meta b { color: var(--text); font-weight: 600; }

.wurzel { display: flex; }
.einzeilig .wurzel { justify-content: center; }
.wurzel-box {
  position: relative; padding: 5px 16px; border-radius: 6px;
  background: var(--text); color: #fff; font-size: 11.5pt; font-weight: 600;
}
.wurzel-box::after { content: ""; position: absolute; top: 100%; height: var(--h); border-left: 1.5px solid var(--linie); }
.einzeilig .wurzel-box::after { left: 50%; }
.mehrzeilig .wurzel-box::after { left: var(--t); }
.leer .wurzel-box::after { display: none; }
.reihen { margin-top: var(--h); }

.reihe {
  position: relative; display: grid; align-items: start;
  grid-template-columns: repeat(var(--spalten), minmax(0, 1fr));
}
.einzeilig .reihe { justify-content: center; grid-template-columns: repeat(var(--spalten), minmax(0, 68mm)); }
.mehrzeilig .reihe { padding-left: calc(2 * var(--t)); padding-bottom: 9px; }
.mehrzeilig .reihe::before { content: ""; position: absolute; left: var(--t); top: 0; bottom: 0; border-left: 1.5px solid var(--linie); }
.mehrzeilig .reihe:last-child { padding-bottom: 0; }
.mehrzeilig .reihe:last-child::before { bottom: auto; height: 1px; }

.ast { position: relative; padding: var(--h) 4px 0; min-width: 0; }
.ast::before, .ast::after {
  content: ""; position: absolute; top: 0; width: 50%; height: var(--h);
  border-top: 1.5px solid var(--linie);
}
.ast::before { left: 0; }
.ast::after { left: 50%; border-left: 1.5px solid var(--linie); }
.ast:first-child::before, .ast:last-child::after { border-top-color: transparent; }
.mehrzeilig .ast:first-child::before { left: calc(-1 * var(--t)); width: calc(50% + var(--t)); border-top-color: var(--linie); }

.karte {
  background: #fff; border: 1px solid var(--rand); border-top: 3px solid var(--farbe, var(--text3));
  border-radius: 5px; overflow-wrap: break-word; -webkit-hyphens: auto; hyphens: auto;
  break-inside: avoid; page-break-inside: avoid;
}
.karte h2 {
  display: flex; flex-wrap: wrap; align-items: baseline; column-gap: 8px;
  margin: 0; padding: 5px 9px; font-size: 10.5pt; line-height: 1.25; font-weight: 600;
  background: color-mix(in srgb, var(--farbe, #888) 9%, #fff);
}
.karte h2:not(:last-child) { border-bottom: 1px solid color-mix(in srgb, var(--farbe, #888) 22%, #fff); }
.anzahl { margin-left: auto; font-size: 7.5pt; font-weight: 400; color: var(--text2); white-space: nowrap; }

.baum, .baum ul { list-style: none; margin: 0; padding: 0; }
.baum { padding: 5px 9px 6px 7px; }
.baum li { position: relative; padding-left: 13px; line-height: 1.32; }
.baum > li { font-size: 9.2pt; color: var(--text); }
.baum ul > li { font-size: 8.6pt; color: var(--text2); }
.baum ul ul > li { font-size: 8.2pt; color: var(--text3); }
.baum > li:has(> ul) > .name { font-weight: 600; }
.baum li::before {
  content: ""; position: absolute; left: 3px; top: 0; width: 7px; height: 0.72em;
  border-left: 1px solid var(--zweig); border-bottom: 1px solid var(--zweig);
}
.baum li:not(:last-child)::after {
  content: ""; position: absolute; left: 3px; top: 0.72em; bottom: 0;
  border-left: 1px solid var(--zweig);
}
/* Tiefe Ebenen weniger einrücken, sonst bricht in schmalen Spalten jedes Wort um */
.baum ul ul ul li { padding-left: 8px; }
.baum ul ul ul li::before { left: 1px; width: 5px; }
.baum ul ul ul li:not(:last-child)::after { left: 1px; }

/* Breite Karten: Unterordner laufen in mehreren Spalten, jeder als eigener Block */
.baum.gruppen { column-gap: 14px; padding-left: 9px; }
.baum.gruppen > li { padding-left: 0; padding-bottom: 4px; break-inside: avoid; page-break-inside: avoid; }
.baum.gruppen > li::before, .baum.gruppen > li::after { display: none; }
.baum.gruppen > li > .name { font-weight: 600; }
.baum.liste { column-gap: 14px; }
.baum.liste > li { break-inside: avoid; page-break-inside: avoid; }

.plus, .muster {
  display: inline-block; margin-left: 5px; padding: 0 4px; border-radius: 3px;
  font-size: 7pt; font-weight: 600; line-height: 1.45; vertical-align: 1px;
  white-space: nowrap; font-style: normal;
}
.plus { background: #edf0f3; color: var(--text2); }
.muster {
  font-weight: 700;
  background: color-mix(in srgb, var(--farbe, #888) 16%, #fff);
  color: color-mix(in srgb, var(--farbe, #888) 72%, #000);
}
.legende {
  margin: 0; padding: 4px 9px 5px; border-top: 1px solid var(--rand);
  font-size: 7.8pt; line-height: 1.35; color: var(--text2);
}
.legende .muster { margin: 0 4px 0 0; }
.am-stueck { white-space: nowrap; }
.info, .fehler { margin-left: 5px; font-size: 7pt; font-weight: 400; white-space: nowrap; }
.info { color: var(--text3); }
.fehler { color: #b42318; }
.mehr { font-style: italic; color: var(--text3); }
.mehr summary { list-style: none; cursor: pointer; }
.mehr summary::-webkit-details-marker { display: none; }
.mehr summary:hover { color: var(--text); text-decoration: underline; }
.mehr ul { font-style: normal; }
.hinweis-leer { margin-top: 14px; text-align: center; font-style: italic; color: var(--text3); }

.fuss {
  margin-top: 10px; padding-top: 5px; border-top: 1px solid var(--rand);
  font-size: 7.3pt; line-height: 1.45; color: var(--text3);
}
.fuss .plus { margin: 0 2px 0 0; }
.fuss.oben { margin: -8px 0 10px; padding-top: 0; border-top: 0; }

/* Sehr große Strukturen: Karten laufen wie Zeitungsspalten über die Seiten */
.fluss .wurzel-box::after { display: none; }
.fluss .reihen { margin-top: 14px; columns: var(--spalten); column-gap: 10px; }
.fluss .ast { padding: 0 0 10px; }
.fluss .ast::before, .fluss .ast::after { display: none; }
.fluss .karte { break-inside: auto; page-break-inside: auto; -webkit-box-decoration-break: clone; box-decoration-break: clone; }
.fluss .karte.kurz { break-inside: avoid; page-break-inside: avoid; }
.fluss .karte h2 { break-after: avoid; page-break-after: avoid; }
.fluss .baum li { break-inside: avoid; }
.fluss .baum li:has(> ul) { break-inside: auto; }
"""


def esc(text) -> str:
    return html.escape(str(text), quote=True)


def legende_text(buchstabe: str, cfg) -> str:
    return "jeweils gleicher Aufbau: " + " · ".join(cfg.muster[buchstabe])


def zusatz_html(k: Ordner, cfg) -> str:
    teile = []
    if k.muster:
        teile.append(f'<span class="muster" title="{esc(legende_text(k.muster, cfg))}">{k.muster}</span>')
    if k.tiefer:
        teile.append(f'<span class="plus" title="{k.tiefer} weitere Unterordner">+{k.tiefer}</span>')
    if cfg.dateien and k.dateien:
        teile.append(f'<span class="info">{dateien_text(k.dateien)}</span>')
    if k.verknuepfung:
        teile.append('<span class="info">Verknüpfung</span>')
    if k.fehler:
        teile.append(f'<span class="fehler">{esc(k.fehler)}</span>')
    return "".join(teile)


def eintrag_html(k: Ordner, cfg) -> str:
    return f'<li><span class="name">{esc(k.name)}</span>{zusatz_html(k, cfg)}{liste_html(k, cfg)}</li>'


def liste_html(k: Ordner, cfg, attr: str = "") -> str:
    if k.muster or not (k.kinder or k.versteckt):
        return ""
    teile = [f"<ul{attr}>"]
    teile += [eintrag_html(c, cfg) for c in k.kinder]
    if k.versteckt:
        rest = "".join(eintrag_html(c, cfg) for c in k.versteckt)
        teile.append(
            f'<li class="mehr"><details><summary>+ {weitere(len(k.versteckt))}</summary>'
            f"<ul>{rest}</ul></details></li>"
        )
    teile.append("</ul>")
    return "".join(teile)


def karte_html(k: Ordner, farbe: str, cfg, breite: int = 1, innen: int = 1, kurz: bool = True) -> str:
    if innen > 1:
        art = "gruppen" if any(c.kinder or c.muster for c in k.kinder) else "liste"
        attr = f' class="baum {art}" style="columns:{innen}"'
    else:
        attr = ' class="baum"'
    gesamt = anzahl_ordner(k)
    anzahl = f'<span class="anzahl">{gesamt} Ordner</span>' if gesamt else ""
    legende = "".join(
        f'<p class="legende"><span class="muster">{b}</span>jeweils gleicher Aufbau: '
        + " · ".join(f'<span class="am-stueck">{esc(n)}</span>' for n in cfg.muster[b])
        + "</p>"
        for b in sorted(muster_in(k))
    )
    klasse = "karte kurz" if kurz else "karte"
    stil = f' style="grid-column:span {breite}"' if breite > 1 else ""
    return (
        f'<section class="ast"{stil}><div class="{klasse}" style="--farbe:{farbe}">'
        f'<h2><span><span class="name">{esc(k.name)}</span>{zusatz_html(k, cfg)}</span>{anzahl}</h2>'
        f"{liste_html(k, cfg, attr)}{legende}</div></section>"
    )


def hinweise(baum: Ordner, cfg, als_html: bool) -> list:
    umfang = f"bis zur {cfg.tiefe}. Ebene" if cfg.tiefe else "alle Ebenen"
    zeilen = [f"Gezeigt werden nur Ordner (keine Dateien), {umfang} unterhalb von „{baum.name}“."]
    if irgendwo(baum, lambda k: k.versteckt):
        beispiel = "„+ 73 weitere“" if als_html else "„... und 73 weitere Ordner“"
        text = f"{beispiel} bedeutet: Der Ordner hat mehr Unterordner, als hier aufgelistet sind."
        zeilen.append(text + (" In der HTML-Datei lassen sie sich per Klick aufklappen." if als_html else ""))
    if irgendwo(baum, lambda k: k.tiefer):
        plus = '<span class="plus">+4</span>' if als_html else "„+4 Unterordner“"
        zeilen.append(
            f"{plus} bedeutet: Der Ordner enthält 4 weitere Unterordner, "
            "die hier nicht einzeln aufgeführt sind."
        )
    return zeilen


def html_dokument(baum: Ordner, wurzelpfad: str, titel: str, cfg, heute: dt.date,
                  zoom: float = 1.0, fluss: bool = False) -> str:
    farbe = {id(k): FARBEN[i % len(FARBEN)] for i, k in enumerate(baum.kinder)}
    wurzel_box = f'<div class="wurzel"><div class="wurzel-box">{esc(baum.name)}</div></div>'
    if not baum.kinder:
        chart = (
            f'<main class="chart einzeilig leer">{wurzel_box}'
            '<p class="hinweis-leer">In diesem Ordner gibt es keine Unterordner.</p></main>'
        )
    elif fluss:
        grenze = zeilen_pro_seite(cfg.papier)
        spalte = seite_mm(cfg.papier)[0] / cfg.spalten
        karten = "".join(
            karte_html(k, farbe[id(k)], cfg, kurz=messe_karte(k, spalte, cfg)[0] <= grenze)
            for k in baum.kinder
        )
        chart = (
            f'<main class="chart fluss">{wurzel_box}'
            f'<div class="reihen" style="--spalten:{cfg.spalten}">{karten}</div></main>'
        )
    else:
        plan = plane_karten(baum, cfg, zoom)[0]
        modus = "einzeilig" if len(plan) == 1 else "mehrzeilig"
        reihen_html = "".join(
            f'<div class="reihe" style="--spalten:{sum(s for _, s, _ in r) if modus == "einzeilig" else cfg.spalten}">'
            + "".join(karte_html(k, farbe[id(k)], cfg, s, innen) for k, s, innen in r)
            + "</div>"
            for r in plan
        )
        chart = f'<main class="chart {modus}">{wurzel_box}<div class="reihen">{reihen_html}</div></main>'

    kopf = [f"<h1>{esc(titel)}</h1>"]
    if cfg.untertitel:
        kopf.append(f'<p class="unter">{esc(cfg.untertitel)}</p>')
    if cfg.pfad_anzeigen:
        kopf.append(f'<p class="pfad">{esc(wurzelpfad)}</p>')
    kopf_html = "".join(kopf)

    umfang = f"bis Ebene {cfg.tiefe}" if cfg.tiefe else "gesamt"
    meta = (
        f"Stand <b>{heute:%d.%m.%Y}</b><br>"
        f"{len(baum.kinder)} Hauptordner · {anzahl_ordner(baum)} Ordner {umfang}"
    )
    fuss = "<br>".join(hinweise(baum, cfg, als_html=True))
    # Bei mehrseitigen Dokumenten steht der Hinweis oben, sonst landet er
    # womöglich allein auf einer leeren letzten Seite.
    if fluss:
        oben, unten = f'<footer class="fuss oben">{fuss}</footer>', ""
    else:
        oben, unten = "", f'<footer class="fuss">{fuss}</footer>'
    papier = re.sub(r"[^A-Za-z0-9 .]", "", cfg.papier).strip() or "A4 landscape"
    css = CSS.replace("__PAPIER__", papier).replace("__ZOOM__", f"{zoom:.2f}")
    seitentitel = esc(titel)

    return f"""<!DOCTYPE html>
<html lang="de">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{seitentitel}</title>
<style>{css}</style>
</head>
<body>
<header class="kopf"><div>{kopf_html}</div><div class="meta">{meta}</div></header>
{oben}{chart}
{unten}
</body>
</html>
"""


def finde_browser():
    """Sucht Microsoft Edge (oder Chrome), um daraus das PDF zu drucken."""
    eigener = os.environ.get("ORGANIGRAMM_BROWSER")
    if eigener and os.path.isfile(eigener):
        return eigener
    if IST_WINDOWS:
        basen = [os.environ.get(v) for v in ("ProgramFiles(x86)", "ProgramFiles", "LOCALAPPDATA")]
        basen = [b for b in basen if b]
        kandidaten = [os.path.join(b, "Microsoft", "Edge", "Application", "msedge.exe") for b in basen]
        kandidaten += [os.path.join(b, "Google", "Chrome", "Application", "chrome.exe") for b in basen]
        for k in kandidaten:
            if os.path.isfile(k):
                return k
    for name in ("msedge", "microsoft-edge", "google-chrome", "chrome", "chromium", "chromium-browser"):
        gefunden = shutil.which(name)
        if gefunden:
            return gefunden
    return None


def erstelle_pdf(html_datei: Path, pdf_datei: Path):
    """Druckt die HTML-Datei mit Edge/Chrome (unsichtbar) als PDF. Liefert (ok, Meldung)."""
    browser = finde_browser()
    if not browser:
        return False, "Microsoft Edge oder Google Chrome wurde nicht gefunden."

    # Eigenes, leeres Profil: so stört ein bereits geöffnetes Edge-Fenster nicht.
    profil = tempfile.mkdtemp(prefix="organigramm_")
    befehl = [
        browser,
        "--headless",
        "--disable-gpu",
        "--disable-sync",
        "--no-first-run",
        "--no-default-browser-check",
        "--disable-extensions",
        f"--user-data-dir={profil}",
        "--no-pdf-header-footer",
        "--print-to-pdf-no-header",
        f"--print-to-pdf={pdf_datei}",
        Path(os.path.abspath(html_datei)).as_uri(),
    ]
    flags = subprocess.CREATE_NO_WINDOW if IST_WINDOWS else 0
    try:
        subprocess.run(befehl, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                       timeout=90, creationflags=flags)
    except subprocess.TimeoutExpired:
        return False, "Der Browser hat zu lange gebraucht."
    except OSError as ex:
        return False, f"Der Browser konnte nicht gestartet werden ({ex})."
    finally:
        for _ in range(20):
            if pdf_datei.exists() and pdf_datei.stat().st_size > 0:
                break
            time.sleep(0.25)
        shutil.rmtree(profil, ignore_errors=True)

    if pdf_datei.exists() and pdf_datei.stat().st_size > 0:
        return True, ""
    return False, "Der Browser hat kein PDF erzeugt."


def seitenzahl(pdf_datei: Path) -> int:
    return len(re.findall(rb"/Type\s*/Page(?![s\w])", pdf_datei.read_bytes()))


def drucke_passend(erzeuge_html, versuche: list, ziel_html: Path, ziel_pdf: Path):
    """Druckt so lange mit kleinerer Schrift, bis das PDF auf eine Seite passt.
    Im kurzen Temp-Pfad, weil der Browser an sehr langen Pfaden scheitert.
    Liefert (ok, Meldung, Seiten, Zoom)."""
    tmp = tempfile.mkdtemp(prefix="organigramm_")
    try:
        probe_html, probe_pdf = Path(tmp) / "o.html", Path(tmp) / "o.pdf"
        for zoom, fluss in versuche:
            text = erzeuge_html(zoom, fluss)
            probe_html.write_text(text, encoding="utf-8")
            if probe_pdf.exists():
                probe_pdf.unlink()
            ok, meldung = erstelle_pdf(probe_html, probe_pdf)
            if not ok:
                return False, meldung, 0, zoom
            seiten = seitenzahl(probe_pdf)
            if seiten <= 1 or fluss:
                break
        ziel_html.write_text(text, encoding="utf-8")
        shutil.copyfile(probe_pdf, ziel_pdf)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    return True, "", seiten, zoom


# ----------------------------------------------------------------------------
# Textbaum
# ----------------------------------------------------------------------------

def zusatz_text(k: Ordner, cfg) -> str:
    teile = []
    if k.muster:
        teile.append(f"Aufbau {k.muster}")
    if k.tiefer:
        teile.append(f"+{k.tiefer} Unterordner")
    if cfg.dateien and k.dateien:
        teile.append(dateien_text(k.dateien))
    if k.verknuepfung:
        teile.append("Verknüpfung")
    if k.fehler:
        teile.append(k.fehler)
    return f"  ({', '.join(teile)})" if teile else ""


def text_baum(baum: Ordner, wurzelpfad: str, titel: str, cfg, heute: dt.date) -> str:
    z = [titel]
    if cfg.untertitel:
        z.append(cfg.untertitel)
    z.append(f"Stand: {heute:%d.%m.%Y}")
    if cfg.pfad_anzeigen:
        z.append(f"Pfad:  {wurzelpfad}")
    z += ["", baum.name]

    def zweig(k: Ordner, praefix: str, ebene: int):
        if k.muster:
            return
        eintraege = [(kind.name + zusatz_text(kind, cfg), kind) for kind in k.kinder]
        if k.versteckt:
            eintraege.append((f"... und {weitere(len(k.versteckt), 'Ordner')}", None))
        for i, (text, kind) in enumerate(eintraege):
            letzter = i == len(eintraege) - 1
            z.append(praefix + ("└── " if letzter else "├── ") + text)
            if kind is not None:
                zweig(kind, praefix + ("    " if letzter else "│   "), ebene + 1)
            if ebene == 0 and not letzter:
                z.append(praefix + "│")   # Leerzeile zwischen den Hauptordnern

    zweig(baum, "", 0)
    if not baum.kinder:
        z.append("(keine Unterordner)")
    z.append("")
    for buchstabe in sorted(muster_in_baum(baum)):
        z.append(f"Aufbau {buchstabe}: {', '.join(cfg.muster[buchstabe])}")
    z += hinweise(baum, cfg, als_html=False)
    return "\n".join(z) + "\n"


def muster_in_baum(baum: Ordner) -> set:
    gefunden = set()
    for k in baum.kinder:
        gefunden |= muster_in(k)
    return gefunden


# ----------------------------------------------------------------------------
# Tabelle für Excel und Word
# ----------------------------------------------------------------------------
# .xlsx und .docx sind ZIP-Archive mit XML darin. Sie entstehen hier direkt,
# damit das Skript weiter ohne Zusatzpakete auskommt.

TAB_SCHRIFT = "Segoe UI"
TAB_TEXT = "1C2632"       # Schrift und Kopfzeile, wie im PDF
TAB_GRAU = "5B6B7C"       # Angaben unter der Überschrift
TAB_BLASS = "7A8693"      # Pfad, Hinweis und Fußzeile
TAB_LINIE = "D8DEE5"      # Linie zwischen zwei Ordnern
TAB_GRUPPE = "9FABB7"     # Linie über jedem Hauptordner
TAB_FLAECHE = "F3F5F7"    # Hintergrund der Hauptordner

XML_KOPF = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
NS_PAKET = "http://schemas.openxmlformats.org/package/2006"
NS_OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_EXCEL = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_WORD = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
TYP_OFFICE = "application/vnd.openxmlformats-officedocument"
TYP_ANGABEN = "application/vnd.openxmlformats-package.core-properties+xml"

# Nummern der Zellformate, wie xlsx_stile() sie anlegt. Bei Hauptordner und Zelle
# kommt die Linie dazu: +0 keine, +1 zwischen Ordnern, +2 über einem Hauptordner.
X_TITEL, X_KOPF, X_HINWEIS, X_HAUPTORDNER, X_ZELLE, X_ENDE = 1, 5, 6, 7, 10, 13
X_EINTRAG = 14           # leere Zelle zum Eintragen, +1 über einem Hauptordner
X_ANGABE = {"unter": (2, 17), "meta": (3, 15), "pfad": (4, 14)}     # Format und Zeilenhöhe
W_ANGABE = {"unter": "Untertitel", "meta": "Angaben", "pfad": "Pfad"}

# So viele Spalteneinheiten von Excel passen bei 10 Punkt auf eine A4-Seite
SEITE_HOCH, SEITE_QUER = 88, 132
ZELLEN_RAND = 2.5        # Abstand zwischen Text und Zellrand, links und rechts zusammen
EINTRAG_BREITE = 24      # so breit ist eine Spalte zum Eintragen mindestens, reicht für einen Namen
# In Word bleiben so kleine Gruppen von Unterordnern auf einer Seite zusammen
ZUSAMMENHALTEN = 10


@dataclass
class Tabelle:
    titel: str
    angaben: list      # Zeilen unter der Überschrift als (Art, Text): "unter", "meta" oder "pfad"
    spalten: list      # Überschriften der Spalten mit Ordnern
    zeilen: list       # je Zeile ein Pfad ab dem Hauptordner, als Tupel
    hinweis: str
    fuss: str          # steht auf jeder Seite unten links
    eintragen: list = field(default_factory=list)    # Überschriften leerer Spalten zum Eintragen


def tabellen_zeilen(baum: Ordner) -> list:
    """Eine Zeile je Ordner ohne Unterordner: sein Pfad ab dem Hauptordner. Muss vor
    kuerzen() laufen, denn die Tabelle listet auch die dort ausgeblendeten Ordner auf."""
    zeilen = []

    def lauf(k: Ordner, pfad: tuple):
        zusatz = k.fehler or ("Verknüpfung" if k.verknuepfung else "")
        pfad += (f"{k.name} ({zusatz})" if zusatz else k.name,)
        if not k.kinder:
            zeilen.append(pfad)
        for c in k.kinder:
            lauf(c, pfad)

    for haupt in baum.kinder:
        lauf(haupt, ())
    return zeilen


def baue_tabelle(zeilen: list, baum: Ordner, wurzelpfad: str, titel: str, cfg, heute: dt.date, gesamt: int) -> Tabelle:
    spalten = max(map(len, zeilen), default=1)
    anzahl = f"{len(baum.kinder)} Hauptordner"
    if gesamt > len(baum.kinder):
        anzahl += f" · {gesamt} Ordner " + (f"bis Ebene {cfg.tiefe}" if cfg.tiefe else "gesamt")
    angaben = [("unter", cfg.untertitel)] if cfg.untertitel else []
    angaben.append(("meta", f"Stand {heute:%d.%m.%Y} · {anzahl}"))
    if cfg.pfad_anzeigen:
        angaben.append(("pfad", wurzelpfad))
    namen = ["Hauptordner", "Unterordner"] + [f"Ebene {i}" for i in range(3, spalten + 1)]
    return Tabelle(
        titel=titel,
        angaben=angaben,
        spalten=["Ordner"] if spalten == 1 else namen,
        zeilen=zeilen or [("(keine Unterordner)",)],
        hinweis=hinweise(baum, cfg, als_html=False)[0],
        fuss=f"{titel} · Stand {heute:%d.%m.%Y}",
        eintragen=cfg.eigene_spalten,
    )


def neue_zellen(zeilen: list, spalten: int) -> list:
    """Je Zeile und Spalte: Beginnt hier ein neuer Ordner? Sonst gehört die Zelle noch
    zum Ordner darüber und bleibt leer."""
    neu, davor = [], None
    for z in zeilen:
        neu.append([davor is None or davor[:j + 1] != z[:j + 1] for j in range(spalten)])
        davor = z
    return neu


def text_breite(text: str, fett: bool = False) -> float:
    """Schätzt, wie breit ein Text in Segoe UI wird. Einheit ist die Spaltenbreite von
    Excel, also etwa eine Ziffer. Mit Excel abgeglichen und eher etwas zu großzügig."""
    breite = 0.0
    for zeichen in text:
        if zeichen in "iljI.,:;|!' ":
            breite += 0.5
        elif zeichen in "ftr()[]-/":
            breite += 0.65
        elif zeichen in "MW@%":
            breite += 1.75
        elif zeichen in "mw&" or zeichen.isupper():
            breite += 1.25
        else:
            breite += 0.95
    return breite * (1.12 if fett else 1.0) + ZELLEN_RAND


def tabellen_layout(t: Tabelle):
    """Teilt die Seitenbreite auf die Spalten auf, erst die mit Ordnern, dann die zum
    Eintragen. Liefert (Querformat?, Breiten in Excel-Einheiten). Jede Spalte bekommt
    Platz für ihren längsten Namen. Einzelne Ausreißer zählen nicht mit, sie brechen
    in der Zelle um."""
    n = len(t.spalten)
    wunsch = []
    for j, kopf in enumerate(t.spalten):
        fett = j == 0 and n > 1
        breiten = sorted(text_breite(text, fett) for text in {z[j] for z in t.zeilen if j < len(z)})
        breite = 0
        if breiten:
            ueblich = breiten[int(0.9 * (len(breiten) - 1))]
            breite = min(breiten[-1], max(1.2 * ueblich, 34))
        wunsch.append(min(max(breite, text_breite(kopf, True), 12), 60))
    # Eine lange Überschrift bricht um, statt den Ordnern den Platz zu nehmen
    wunsch += [min(max(text_breite(kopf, True), EINTRAG_BREITE), 1.5 * EINTRAG_BREITE) for kopf in t.eintragen]
    quer = sum(wunsch) > 1.03 * SEITE_HOCH
    seite = SEITE_QUER if quer else SEITE_HOCH
    return quer, [round(breite * seite / sum(wunsch), 1) for breite in wunsch]


def xml_text(text) -> str:
    """Maskiert Text für XML und lässt Zeichen weg, die dort nicht erlaubt sind."""
    return html.escape(re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f￾￿]", "", str(text)), quote=True)


def office_datei(hauptteil: str, teile: dict, titel: str) -> bytes:
    """Packt {Name im Archiv: (Inhaltstyp, XML)} zu einer Office-Datei. hauptteil ist das Dokument selbst."""
    angaben = (
        f'<cp:coreProperties xmlns:cp="{NS_PAKET}/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        f"<dc:title>{xml_text(titel)}</dc:title><dc:creator>Ordner-Organigramm</dc:creator>"
        f'<dcterms:created xsi:type="dcterms:W3CDTF">{dt.datetime.now(dt.timezone.utc):%Y-%m-%dT%H:%M:%SZ}'
        "</dcterms:created></cp:coreProperties>"
    )
    teile = {**teile, "docProps/core.xml": (TYP_ANGABEN, angaben)}
    typen = (
        f'<Types xmlns="{NS_PAKET}/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        + "".join(f'<Override PartName="/{name}" ContentType="{typ}"/>' for name, (typ, _) in teile.items() if typ)
        + "</Types>"
    )
    start = beziehungen([
        (f"{NS_OFFICE}/officeDocument", hauptteil),
        (f"{NS_PAKET}/relationships/metadata/core-properties", "docProps/core.xml"),
    ])
    puffer = io.BytesIO()
    with zipfile.ZipFile(puffer, "w", zipfile.ZIP_DEFLATED) as archiv:
        inhalte = {"[Content_Types].xml": typen, "_rels/.rels": start}
        inhalte.update((name, inhalt) for name, (_, inhalt) in teile.items())
        for name, inhalt in inhalte.items():
            # "replace": Ordnernamen mit kaputten Unicode-Zeichen sollen den Export nicht abbrechen
            archiv.writestr(name, (XML_KOPF + inhalt).encode("utf-8", "replace"))
    return puffer.getvalue()


def beziehungen(ziele: list) -> str:
    """Verweise auf andere Teile der Datei. Der erste heißt rId1, der zweite rId2 ..."""
    return (
        f'<Relationships xmlns="{NS_PAKET}/relationships">'
        + "".join(f'<Relationship Id="rId{i}" Type="{typ}" Target="{ziel}"/>' for i, (typ, ziel) in enumerate(ziele, 1))
        + "</Relationships>"
    )


def spalte_xlsx(i: int) -> str:
    """0 -> A, 25 -> Z, 26 -> AA"""
    name, i = "", i + 1
    while i:
        i, rest = divmod(i - 1, 26)
        name = chr(65 + rest) + name
    return name


def xlsx_stile() -> str:
    def schrift(groesse, farbe=TAB_TEXT, fett=False, name=TAB_SCHRIFT):
        return (f'<font>{"<b/>" if fett else ""}<sz val="{groesse}"/><color rgb="FF{farbe}"/>'
                f'<name val="{name}"/><family val="{3 if name == "Consolas" else 2}"/></font>')

    def flaeche(farbe):
        return (f'<fill><patternFill patternType="solid"><fgColor rgb="FF{farbe}"/>'
                '<bgColor indexed="64"/></patternFill></fill>')

    def linien_an(oben="", links=""):
        def seite(name, farbe):
            return f'<{name} style="thin"><color rgb="FF{farbe}"/></{name}>' if farbe else f"<{name}/>"
        return f'<border>{seite("left", links)}<right/>{seite("top", oben)}<bottom/><diagonal/></border>'

    schriften = [
        schrift(10), schrift(16, fett=True), schrift(10, TAB_GRAU), schrift(9, TAB_GRAU),
        schrift(8, TAB_BLASS, name="Consolas"), schrift(10, "FFFFFF", True), schrift(10, fett=True),
        schrift(8, TAB_BLASS),
    ]
    flaechen = [
        '<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>',
        flaeche(TAB_TEXT), flaeche(TAB_FLAECHE),
    ]
    # Die letzten beiden haben links einen Strich: Er trennt die Spalten zum Eintragen ab
    linien = [linien_an(), linien_an(TAB_LINIE), linien_an(TAB_GRUPPE),
              linien_an(TAB_LINIE, TAB_LINIE), linien_an(TAB_GRUPPE, TAB_LINIE)]
    mitte = '<alignment vertical="center"/>'
    kopf = '<alignment horizontal="left" vertical="center" wrapText="1" indent="1"/>'
    zelle = '<alignment horizontal="left" vertical="center" wrapText="1" indent="1"/>'
    # (Schrift, Fläche, Linie, Ausrichtung) in der Reihenfolge der X_-Nummern
    formate = [(0, 0, 0, ""), (1, 0, 0, mitte), (2, 0, 0, mitte), (3, 0, 0, mitte), (4, 0, 0, mitte),
               (5, 2, 0, kopf), (7, 0, 0, mitte)]
    formate += [(6, 3, linie, zelle) for linie in range(3)] + [(0, 0, linie, zelle) for linie in range(3)]
    formate.append((0, 0, 2, ""))
    formate += [(0, 0, 3, zelle), (0, 0, 4, zelle)]
    xfs = "".join(
        f'<xf numFmtId="0" fontId="{s}" fillId="{f}" borderId="{l}" xfId="0" applyFont="1" applyFill="1" '
        f'applyBorder="1" applyAlignment="1">{a}</xf>'
        for s, f, l, a in formate
    )
    return (
        f'<styleSheet xmlns="{NS_EXCEL}">'
        f'<fonts count="{len(schriften)}">{"".join(schriften)}</fonts>'
        f'<fills count="{len(flaechen)}">{"".join(flaechen)}</fills>'
        f'<borders count="{len(linien)}">{"".join(linien)}</borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        f'<cellXfs count="{len(formate)}">{xfs}</cellXfs>'
        '<cellStyles count="1"><cellStyle name="Standard" xfId="0" builtinId="0"/></cellStyles>'
        # Format 0 der bedingten Formatierung: Zellinhalt nicht anzeigen
        '<dxfs count="1"><dxf><numFmt numFmtId="164" formatCode=";;;"/></dxf></dxfs>'
        "</styleSheet>"
    )


def xlsx_daten(t: Tabelle) -> bytes:
    """Die Tabelle als Excel-Datei. Jede Zeile enthält den ganzen Pfad, damit Filtern und
    Sortieren funktionieren. Wiederholte Namen blendet eine bedingte Formatierung aus."""
    n = len(t.spalten)                      # Spalten mit Ordnern, rechts davon die zum Eintragen
    koepfe = t.spalten + t.eintragen
    # Zusammen sind die Spalten so breit wie die Seite, dann druckt Excel in voller Größe
    quer, breiten = tabellen_layout(t)
    rechts = spalte_xlsx(len(koepfe) - 1)
    blatt = "Ordnerstruktur"
    # Feste Zeilenhöhe für etwas Luft, mit Spalte zum Eintragen genug für Handschrift
    hoehe = 24 if t.eintragen else 19.5

    def zelle(spalte, zeile, stil, text=""):
        ort = f'r="{spalte_xlsx(spalte)}{zeile}" s="{stil}"'
        if not text:
            return f"<c {ort}/>"
        return f'<c {ort} t="inlineStr"><is><t xml:space="preserve">{xml_text(text)}</t></is></c>'

    def reihe(zeile, zellen, hoehe=0):
        mass = f' ht="{hoehe}" customHeight="1"' if hoehe else ""
        return f'<row r="{zeile}"{mass}>{"".join(zellen)}</row>'

    reihen = [reihe(1, [zelle(0, 1, X_TITEL, t.titel)], 27)]
    for art, text in t.angaben:
        zeile = len(reihen) + 1
        stil, angabe_hoehe = X_ANGABE[art]
        reihen.append(reihe(zeile, [zelle(0, zeile, stil, text)], angabe_hoehe))
    reihen.append(reihe(len(reihen) + 1, [], 8))
    kopf = len(reihen) + 1
    # Passt eine Überschrift nicht in ihre Spalte, bricht sie um und Excel bestimmt die Höhe
    passt = all(text_breite(name, True) <= breiten[j] for j, name in enumerate(koepfe))
    reihen.append(reihe(kopf, [zelle(j, kopf, X_KOPF, name) for j, name in enumerate(koepfe)], 24 if passt else 0))

    for z, neu in zip(t.zeilen, neue_zellen(t.zeilen, n)):
        zeile = len(reihen) + 1
        zellen, einzeilig = [], True
        for j in range(n):
            haupt = j == 0 and n > 1
            text = z[j] if j < len(z) else ""
            linie = 2 if neu[0] and n > 1 else 1 if neu[j] else 0
            zellen.append(zelle(j, zeile, (X_HAUPTORDNER if haupt else X_ZELLE) + linie, text))
            if neu[j] and text_breite(text, haupt) > breiten[j]:
                einzeilig = False
        leer = X_EINTRAG + (1 if neu[0] and n > 1 else 0)
        zellen += [zelle(j, zeile, leer) for j in range(n, len(koepfe))]
        # Bricht ein langer Name um, bestimmt Excel die Höhe selbst
        reihen.append(reihe(zeile, zellen, hoehe if einzeilig else 0))
    letzte = len(reihen)
    reihen.append(reihe(letzte + 1, [zelle(j, letzte + 1, X_ENDE) for j in range(len(koepfe))], 8))
    reihen.append(reihe(letzte + 2, [zelle(0, letzte + 2, X_HINWEIS, t.hinweis)], 15))

    verbergen = ""
    for j in range(n - 1):
        gleich = [f"${spalte_xlsx(i)}{kopf + 1}=${spalte_xlsx(i)}{kopf}" for i in range(j + 1)]
        formel = gleich[0] if j == 0 else f"AND({','.join(gleich)})"
        verbergen += (
            f'<conditionalFormatting sqref="{spalte_xlsx(j)}{kopf + 1}:{spalte_xlsx(j)}{letzte}">'
            f'<cfRule type="expression" dxfId="0" priority="{j + 1}"><formula>{formel}</formula></cfRule>'
            "</conditionalFormatting>"
        )

    # In Kopf- und Fußzeilen leitet & einen Code ein: &L links, &R rechts, &8 Größe, &K Farbe
    stil = f"&amp;8&amp;K{TAB_BLASS}"
    fuss = f"&amp;L{stil}{xml_text(t.fuss[:120].replace('&', '&&'))}&amp;R{stil}Seite &amp;P von &amp;N"
    spalten = "".join(
        f'<col min="{j}" max="{j}" width="{breite}" customWidth="1"/>' for j, breite in enumerate(breiten, 1)
    )
    blatt_xml = (
        f'<worksheet xmlns="{NS_EXCEL}">'
        '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>'
        f'<dimension ref="A1:{rechts}{letzte + 2}"/>'
        '<sheetViews><sheetView showGridLines="0" workbookViewId="0">'
        f'<pane ySplit="{kopf}" topLeftCell="A{kopf + 1}" activePane="bottomLeft" state="frozen"/>'
        f'<selection pane="bottomLeft" activeCell="A{kopf + 1}" sqref="A{kopf + 1}"/>'
        "</sheetView></sheetViews>"
        '<sheetFormatPr defaultRowHeight="15"/>'
        f"<cols>{spalten}</cols>"
        f'<sheetData>{"".join(reihen)}</sheetData>'
        f'<autoFilter ref="A{kopf}:{rechts}{letzte}"/>'
        f"{verbergen}"
        '<printOptions horizontalCentered="1"/>'
        '<pageMargins left="0.6" right="0.6" top="0.7" bottom="0.7" header="0.3" footer="0.35"/>'
        f'<pageSetup paperSize="9" orientation="{"landscape" if quer else "portrait"}" fitToHeight="0"/>'
        f"<headerFooter><oddFooter>{fuss}</oddFooter></headerFooter>"
        "</worksheet>"
    )
    mappe = (
        f'<workbook xmlns="{NS_EXCEL}" xmlns:r="{NS_OFFICE}">'
        "<bookViews><workbookView/></bookViews>"
        f'<sheets><sheet name="{blatt}" sheetId="1" r:id="rId1"/></sheets>'
        "<definedNames>"
        f'<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">'
        f"{blatt}!$A${kopf}:${rechts}${letzte}</definedName>"
        f'<definedName name="_xlnm.Print_Area" localSheetId="0">{blatt}!$A$1:${rechts}${letzte + 2}</definedName>'
        # Die Kopfzeile steht auf jeder gedruckten Seite oben
        f'<definedName name="_xlnm.Print_Titles" localSheetId="0">{blatt}!${kopf}:${kopf}</definedName>'
        "</definedNames></workbook>"
    )
    typ = f"{TYP_OFFICE}.spreadsheetml"
    return office_datei("xl/workbook.xml", {
        "xl/workbook.xml": (f"{typ}.sheet.main+xml", mappe),
        "xl/_rels/workbook.xml.rels": ("", beziehungen([
            (f"{NS_OFFICE}/worksheet", "worksheets/sheet1.xml"), (f"{NS_OFFICE}/styles", "styles.xml"),
        ])),
        "xl/worksheets/sheet1.xml": (f"{typ}.worksheet+xml", blatt_xml),
        "xl/styles.xml": (f"{typ}.styles+xml", xlsx_stile()),
    }, t.titel)


def docx_stile(groesse: int) -> str:
    """Formatvorlagen für Word. groesse ist die Schrift in der Tabelle, in halben Punkt."""
    def schrift(halbe, farbe="", fett=False, name=""):
        return (
            (f'<w:rFonts w:ascii="{name}" w:hAnsi="{name}" w:eastAsia="{name}" w:cs="{name}"/>' if name else "")
            + ("<w:b/>" if fett else "") + (f'<w:color w:val="{farbe}"/>' if farbe else "")
            + f'<w:sz w:val="{halbe}"/><w:szCs w:val="{halbe}"/>'
        )

    def stil(kennung, name, lauf, absatz="", basis="Standard"):
        return (
            f'<w:style w:type="paragraph" w:styleId="{kennung}"><w:name w:val="{name}"/>'
            f'<w:basedOn w:val="{basis}"/><w:qFormat/>'
            + (f"<w:pPr>{absatz}</w:pPr>" if absatz else "") + f"<w:rPr>{lauf}</w:rPr></w:style>"
        )

    strich = (f'<w:pBdr><w:bottom w:val="single" w:sz="12" w:space="1" w:color="{TAB_TEXT}"/></w:pBdr>'
              '<w:spacing w:before="60" w:after="240"/>')
    return (
        f'<w:styles xmlns:w="{NS_WORD}"><w:docDefaults>'
        f'<w:rPrDefault><w:rPr>{schrift(20, TAB_TEXT, name=TAB_SCHRIFT)}'
        '<w:lang w:val="de-DE" w:eastAsia="de-DE" w:bidi="ar-SA"/></w:rPr></w:rPrDefault>'
        '<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault>'
        "</w:docDefaults>"
        '<w:style w:type="paragraph" w:default="1" w:styleId="Standard"><w:name w:val="Normal"/><w:qFormat/></w:style>'
        '<w:style w:type="table" w:default="1" w:styleId="NormaleTabelle"><w:name w:val="Normal Table"/>'
        '<w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/>'
        '<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/>'
        '<w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>'
        + stil("Titel", "Title", schrift(34, fett=True), '<w:spacing w:after="40"/>')
        + stil("Untertitel", "Subtitle", schrift(20, TAB_GRAU), '<w:spacing w:after="40"/>')
        + stil("Angaben", "Angaben", schrift(17, TAB_GRAU))
        + stil("Pfad", "Pfad", schrift(16, TAB_BLASS, name="Consolas"), '<w:spacing w:before="30"/>')
        + stil("Linie", "Linie unter dem Kopf", schrift(4), strich)
        + stil("Tabellenkopf", "Tabellenkopf", schrift(groesse, "FFFFFF", True))
        + stil("Zelle", "Tabellenzelle", schrift(groesse))
        + stil("Hauptordner", "Hauptordner", schrift(groesse, fett=True), basis="Zelle")
        + stil("Hinweis", "Hinweis", schrift(15, TAB_BLASS), '<w:spacing w:before="160"/>')
        + stil("Fusszeile", "Footer", schrift(15, TAB_BLASS))
        + "</w:styles>"
    )


def docx_daten(t: Tabelle) -> bytes:
    """Die Tabelle als Word-Datei. Ein Ordner mit mehreren Unterordnern steht einmal
    in einer verbundenen Zelle, die Kopfzeile wiederholt sich auf jeder Seite."""
    n = len(t.spalten)                      # Spalten mit Ordnern, rechts davon die zum Eintragen
    koepfe = t.spalten + t.eintragen
    quer, anteile = tabellen_layout(t)
    breit, hoch = (16838, 11906) if quer else (11906, 16838)     # A4 in Twips (1/20 Punkt)
    rand = 1134                                                    # 2 cm
    breite = breit - 2 * rand
    spalten = [round(anteil * breite / sum(anteile)) for anteil in anteile]
    spalten[-1] += breite - sum(spalten)

    def absatz(text="", stil="", zusammen=False):
        stil = f'<w:pPr><w:pStyle w:val="{stil}"/>{"<w:keepNext/>" if zusammen else ""}</w:pPr>' if stil else ""
        lauf = f'<w:r><w:t xml:space="preserve">{xml_text(text)}</w:t></w:r>' if text else ""
        return f"<w:p>{stil}{lauf}</w:p>"

    def zelle(j, text, stil, eigenschaften="", zusammen=False):
        return (f'<w:tc><w:tcPr><w:tcW w:w="{spalten[j]}" w:type="dxa"/>{eigenschaften}</w:tcPr>'
                f"{absatz(text, stil, zusammen)}</w:tc>")

    dunkel = f'<w:shd w:val="clear" w:color="auto" w:fill="{TAB_TEXT}"/><w:vAlign w:val="center"/>'
    flaeche = f'<w:shd w:val="clear" w:color="auto" w:fill="{TAB_FLAECHE}"/>'
    oben = f'<w:top w:val="single" w:sz="8" w:space="0" w:color="{TAB_GRUPPE}"/>'
    links = f'<w:left w:val="single" w:sz="4" w:space="0" w:color="{TAB_LINIE}"/>'
    gruppe = f"<w:tcBorders>{oben}</w:tcBorders>"
    reihen = [
        '<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="420" w:hRule="atLeast"/><w:tblHeader/></w:trPr>'
        + "".join(zelle(j, name, "Tabellenkopf", dunkel) for j, name in enumerate(koepfe)) + "</w:tr>"
    ]
    neu = neue_zellen(t.zeilen, n)

    # Zeilen, die mit der nächsten auf derselben Seite bleiben: kleine Gruppen von
    # Unterordnern ganz, und ein Hauptordner steht nie allein am Seitenende.
    zusammen = [neu[i][0] and not neu[i + 1][0] for i in range(len(neu) - 1)] + [False]
    start = 0
    for i in range(1, len(neu) + 1):
        if i == len(neu) or neu[i][max(n - 2, 0)]:      # hier endet eine Gruppe
            if i - start <= ZUSAMMENHALTEN:
                zusammen[start:i - 1] = [True] * (i - 1 - start)
            start = i

    for i, z in enumerate(t.zeilen):
        zellen = []
        for j in range(n):
            haupt = j == 0 and n > 1
            if not neu[i][j]:
                verbunden = "<w:vMerge/>"
            elif i + 1 < len(neu) and not neu[i + 1][j]:
                verbunden = '<w:vMerge w:val="restart"/>'
            else:
                verbunden = ""
            eigenschaften = verbunden + (gruppe if neu[i][0] and n > 1 else "") + (flaeche if haupt else "")
            text = z[j] if neu[i][j] and j < len(z) else ""
            zellen.append(zelle(j, text, "Hauptordner" if haupt else "Zelle", eigenschaften, zusammen[i]))
        # Leere Zellen zum Eintragen, ein Strich links trennt sie von den Ordnern
        leer = f'<w:tcBorders>{oben if neu[i][0] and n > 1 else ""}{links}</w:tcBorders>'
        zellen += [zelle(j, "", "Zelle", leer, zusammen[i]) for j in range(n, len(koepfe))]
        reihen.append(f'<w:tr><w:trPr><w:cantSplit/></w:trPr>{"".join(zellen)}</w:tr>')

    raster = "".join(f'<w:gridCol w:w="{b}"/>' for b in spalten)
    luft = 110 if t.eintragen else 60       # über und unter dem Text, mehr Platz für Handschrift
    tabelle = (
        f'<w:tbl><w:tblPr><w:tblW w:w="{breite}" w:type="dxa"/><w:tblBorders>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="{TAB_GRUPPE}"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{TAB_LINIE}"/>'
        '</w:tblBorders><w:tblLayout w:type="fixed"/>'
        f'<w:tblCellMar><w:top w:w="{luft}" w:type="dxa"/><w:left w:w="115" w:type="dxa"/>'
        f'<w:bottom w:w="{luft}" w:type="dxa"/><w:right w:w="115" w:type="dxa"/></w:tblCellMar>'
        f'</w:tblPr><w:tblGrid>{raster}</w:tblGrid>{"".join(reihen)}</w:tbl>'
    )
    kopf = [absatz(t.titel, "Titel")] + [absatz(text, W_ANGABE[art]) for art, text in t.angaben]
    kopf.append(absatz(stil="Linie"))
    ausrichtung = ' w:orient="landscape"' if quer else ""
    dokument = (
        f'<w:document xmlns:w="{NS_WORD}" xmlns:r="{NS_OFFICE}"><w:body>'
        f'{"".join(kopf)}{tabelle}{absatz(t.hinweis, "Hinweis")}'
        '<w:sectPr><w:footerReference w:type="default" r:id="rId3"/>'
        f'<w:pgSz w:w="{breit}" w:h="{hoch}"{ausrichtung}/>'
        f'<w:pgMar w:top="{rand}" w:right="{rand}" w:bottom="{rand}" w:left="{rand}" '
        'w:header="567" w:footer="567" w:gutter="0"/></w:sectPr></w:body></w:document>'
    )

    def feld(name):
        return f'<w:fldSimple w:instr=" {name} "><w:r><w:t>1</w:t></w:r></w:fldSimple>'

    fuss = (
        f'<w:ftr xmlns:w="{NS_WORD}"><w:p><w:pPr><w:pStyle w:val="Fusszeile"/>'
        f'<w:tabs><w:tab w:val="right" w:pos="{breite}"/></w:tabs></w:pPr>'
        f'<w:r><w:t xml:space="preserve">{xml_text(t.fuss)}</w:t></w:r><w:r><w:tab/></w:r>'
        f'<w:r><w:t xml:space="preserve">Seite </w:t></w:r>{feld("PAGE")}'
        f'<w:r><w:t xml:space="preserve"> von </w:t></w:r>{feld("NUMPAGES")}</w:p></w:ftr>'
    )
    einstellungen_xml = (
        # Ordnernamen nicht rot unterkringeln, und kein „Kompatibilitätsmodus“ in der Titelleiste
        f'<w:settings xmlns:w="{NS_WORD}"><w:hideSpellingErrors/><w:hideGrammaticalErrors/>'
        '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" '
        'w:val="15"/></w:compat></w:settings>'
    )
    typ = f"{TYP_OFFICE}.wordprocessingml"
    return office_datei("word/document.xml", {
        "word/document.xml": (f"{typ}.document.main+xml", dokument),
        "word/_rels/document.xml.rels": ("", beziehungen([
            (f"{NS_OFFICE}/styles", "styles.xml"), (f"{NS_OFFICE}/settings", "settings.xml"),
            (f"{NS_OFFICE}/footer", "footer1.xml"),
        ])),
        "word/styles.xml": (f"{typ}.styles+xml", docx_stile(20 if len(koepfe) <= 4 else 18 if len(koepfe) <= 6 else 16)),
        "word/settings.xml": (f"{typ}.settings+xml", einstellungen_xml),
        "word/footer1.xml": (f"{typ}.footer+xml", fuss),
    }, t.titel)


def speichere(datei: Path, daten: bytes) -> Path:
    """Schreibt die Datei. Ist die alte gerade in Excel oder Word geöffnet, entsteht
    daneben eine neue mit der Uhrzeit im Namen."""
    try:
        datei.write_bytes(daten)
    except PermissionError:
        datei = datei.with_name(f"{datei.stem}_{dt.datetime.now():%H%M%S}{datei.suffix}")
        datei.write_bytes(daten)
    return datei


# ----------------------------------------------------------------------------
# Ablauf
# ----------------------------------------------------------------------------

def dateiname(text: str) -> str:
    s = re.sub(r'[\\/:*?"<>|]+', "", text).strip()
    return re.sub(r"\s+", "_", s) or "Ordnerstruktur"


def ist_schreibbar(ordner: Path) -> bool:
    try:
        ordner.mkdir(parents=True, exist_ok=True)
        probe = ordner / ".organigramm_probe"
        probe.write_text("x", encoding="utf-8")
        probe.unlink()
        return True
    except OSError:
        return False


def oeffne(pfad: Path):
    try:
        if IST_WINDOWS:
            os.startfile(str(pfad))  # noqa: S606
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(pfad)])
        else:
            subprocess.Popen(["xdg-open", str(pfad)], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    except Exception:
        pass


def desktop_ordner() -> Path:
    """Der echte Desktop, auch wenn er z. B. nach OneDrive umgeleitet ist."""
    if IST_WINDOWS:
        puffer = ctypes.create_unicode_buffer(260)
        if ctypes.windll.shell32.SHGetFolderPathW(0, 0x10, 0, 0, puffer) == 0 and puffer.value:
            return Path(puffer.value)
    return Path.home() / "Desktop"


def einstellungen(argumente=None):
    p = argparse.ArgumentParser(
        description="Erstellt aus einer Ordnerstruktur ein Organigramm als PDF, HTML und TXT "
                    "und dazu eine Tabelle für Excel und Word (nur Ordner, keine Dateien).",
    )
    p.add_argument("ordner", nargs="?", default=ORDNER, help="Ordner, der dargestellt werden soll")
    p.add_argument("--tiefe", type=int, default=MAX_TIEFE, help=f"Anzahl Ebenen, 0 = alle (Standard: {MAX_TIEFE or 'alle'})")
    p.add_argument("--titel", default=TITEL, help="Überschrift")
    p.add_argument("--untertitel", default=UNTERTITEL, help="Zeile unter der Überschrift")
    p.add_argument("--spalten", type=int, default=MAX_SPALTEN, help=f"Spalten pro Seite (Standard {MAX_SPALTEN})")
    p.add_argument("--max", dest="max_pro_ordner", type=int, default=MAX_PRO_ORDNER,
                   help=f"höchstens so viele Unterordner je Ordner auflisten, 0 = nichts kürzen (Standard {MAX_PRO_ORDNER})")
    p.add_argument("--max-haupt", dest="max_unter_haupt", type=int, default=None,
                   help=f"dasselbe direkt unter den Hauptordnern (Standard {MAX_UNTER_HAUPTORDNER})")
    p.add_argument("--nicht-zusammenfassen", dest="zusammenfassen", action="store_false",
                   default=GLEICHE_ZUSAMMENFASSEN, help="gleich aufgebaute Ordner einzeln auflisten")
    p.add_argument("--dateien", action="store_true", default=DATEIEN_ZAEHLEN, help="Anzahl Dateien je Ordner anzeigen")
    p.add_argument("--ohne-pfad", dest="pfad_anzeigen", action="store_false", default=PFAD_ANZEIGEN,
                   help="Pfad nicht im Dokument anzeigen")
    p.add_argument("--papier", default=PAPIER, help='z. B. "A4 landscape", "A4 portrait", "A3 landscape"')
    p.add_argument("--ausgabe", default=AUSGABE_ORDNER, help="Ordner für die Ergebnisse")
    p.add_argument("--kein-pdf", dest="pdf", action="store_false", default=PDF_ERSTELLEN, help="kein PDF erzeugen")
    p.add_argument("--kein-excel", dest="excel", action="store_false", default=EXCEL_ERSTELLEN,
                   help="keine Tabelle für Excel erzeugen")
    p.add_argument("--kein-word", dest="word", action="store_false", default=WORD_ERSTELLEN,
                   help="keine Tabelle für Word erzeugen")
    p.add_argument("--eigene-spalte", default=EIGENE_SPALTE, metavar="NAME",
                   help='leere Spalte zum Eintragen an die Tabelle anhängen, z. B. "Zuständig" (mehrere mit ; trennen)')
    p.add_argument("--nicht-oeffnen", dest="oeffnen", action="store_false", default=PDF_OEFFNEN,
                   help="Ergebnis am Ende nicht automatisch öffnen")
    cfg = p.parse_args(argumente)
    cfg.ignorieren = IGNORIEREN
    cfg.versteckte_ignorieren = VERSTECKTE_IGNORIEREN
    cfg.tiefe = max(0, cfg.tiefe)
    cfg.spalten = max(1, cfg.spalten)
    cfg.max_pro_ordner = max(0, cfg.max_pro_ordner)
    if cfg.max_unter_haupt is None:
        # --max 0 heißt: wirklich gar nichts kürzen
        cfg.max_unter_haupt = MAX_UNTER_HAUPTORDNER if cfg.max_pro_ordner else 0
    cfg.max_unter_haupt = max(0, cfg.max_unter_haupt)
    cfg.eigene_spalten = [name.strip() for name in cfg.eigene_spalte.split(";") if name.strip()]
    cfg.muster = {}
    return cfg


class OrganigrammFehler(Exception):
    """Ein Problem, das sich dem Anwender verständlich erklären lässt."""


@dataclass
class Ergebnis:
    ausgabe: Path
    html_datei: Path
    txt_datei: Path
    pdf_datei: Path = None     # None, wenn kein PDF entstanden ist
    xlsx_datei: Path = None    # None, wenn keine Tabelle gewünscht war
    docx_datei: Path = None
    pdf_meldung: str = ""
    seiten: int = 0
    zoom: float = 1.0
    gesamt: int = 0
    aufgefuehrt: int = 0


def erstelle(cfg, melde=print, fortschritt=None, abbruch=None) -> Ergebnis:
    """Liest den Ordner und schreibt PDF, HTML, TXT und die Tabellen. Fortschritt geht an melde().
    fortschritt und abbruch gelten wie bei Leser nur für das Einlesen."""
    # In CMD wird aus "D:\Ordner\" ein D:\Ordner" - das Anführungszeichen entfernen
    roh = cfg.ordner.strip().strip('"').strip()
    if not roh:
        # Ohne diese Prüfung würde abspath() den aktuellen Ordner nehmen
        raise OrganigrammFehler(
            "Es ist kein Ordner angegeben.\n\n"
            "Bitte oben im Skript bei ORDNER eintragen oder beim Start angeben:\n"
            '  py ordner_organigramm_v2.py "D:\\Ordner"'
        )
    wurzel = os.path.abspath(os.path.expandvars(os.path.expanduser(roh)))
    if not os.path.isdir(wurzel):
        raise OrganigrammFehler(
            f"Ordner nicht gefunden:\n  {wurzel}\n\n"
            "Bitte prüfen:\n"
            "  - Ist der Pfad richtig geschrieben?\n"
            "  - Ist das Netzlaufwerk verbunden (im Explorer erreichbar)?\n"
            "  - Läuft das Programm als Administrator? Dann sind Netzlaufwerke oft unsichtbar."
        )

    name = os.path.basename(wurzel.rstrip("\\/")) or wurzel
    titel = cfg.titel.strip() or f"Ordnerstruktur {name}"

    umfang = f"bis Ebene {cfg.tiefe}" if cfg.tiefe else "alle Ebenen"
    melde(f"Lese Ordnerstruktur ({umfang}):\n  {wurzel}")
    start = time.time()
    leser = Leser(cfg, melde, fortschritt, abbruch)
    baum = leser.lies(wurzel, name)
    if baum.fehler:
        raise OrganigrammFehler(f"Der Ordner kann nicht gelesen werden ({baum.fehler}):\n  {wurzel}")
    gesamt = anzahl_ordner(baum)
    zeilen = tabellen_zeilen(baum) if cfg.excel or cfg.word else []
    if cfg.zusammenfassen:
        cfg.muster = finde_muster(baum)
    kuerzen(baum, cfg)
    melde(f"  {len(baum.kinder)} Hauptordner, {gesamt} Ordner gelesen ({time.time() - start:.1f} s), "
          f"{aufgefuehrt(baum)} davon einzeln aufgeführt")

    ausgabe = Path(os.path.abspath(cfg.ausgabe)) if cfg.ausgabe else Path(os.path.dirname(os.path.abspath(__file__)))
    if not ist_schreibbar(ausgabe):
        ersatz = desktop_ordner()
        ausgabe = ersatz if ist_schreibbar(ersatz) else Path.home()
        melde(f"  Hinweis: Im Zielordner darf nicht geschrieben werden, nehme stattdessen {ausgabe}")

    heute = dt.date.today()
    basis = f"{dateiname(titel)}_{heute:%Y-%m-%d}"
    html_datei = ausgabe / f"{basis}.html"
    txt_datei = ausgabe / f"{basis}.txt"
    pdf_datei = ausgabe / f"{basis}.pdf"

    hoehe = plane_karten(baum, cfg)[1] if baum.kinder else 0
    seite = zeilen_pro_seite(cfg.papier)

    def erzeuge_html(zoom: float, fluss: bool) -> str:
        return html_dokument(baum, wurzel, titel, cfg, heute, zoom, fluss)

    # Viel zu groß für eine Seite (z. B. mit --max 0)? Dann gleich über mehrere Seiten
    versuche = [] if hoehe > 2.5 * seite else [(z, False) for z in ZOOM_STUFEN]
    versuche.append((1.0, True))
    # Ohne PDF zählt die Schätzung: So passt auch der Ausdruck aus dem Browser
    geschaetzt = max(min(ZOOM_STUFEN), min(1.0, seite / max(hoehe, 1)))
    html_datei.write_text(erzeuge_html(geschaetzt, hoehe > 2.5 * seite), encoding="utf-8")
    txt_datei.write_text(text_baum(baum, wurzel, titel, cfg, heute), encoding="utf-8-sig")

    xlsx_datei = docx_datei = None
    if cfg.excel or cfg.word:
        tabelle = baue_tabelle(zeilen, baum, wurzel, titel, cfg, heute, gesamt)
        if cfg.excel:
            xlsx_datei = speichere(ausgabe / f"{basis}.xlsx", xlsx_daten(tabelle))
        if cfg.word:
            docx_datei = speichere(ausgabe / f"{basis}.docx", docx_daten(tabelle))

    pdf_ok, meldung, seiten, zoom = False, "", 0, 1.0
    if cfg.pdf:
        if pdf_datei.exists():
            try:
                pdf_datei.unlink()
            except OSError:   # z. B. noch im PDF-Viewer geöffnet
                pdf_datei = ausgabe / f"{basis}_{dt.datetime.now():%H%M%S}.pdf"
        melde("Erstelle PDF ...")
        pdf_ok, meldung, seiten, zoom = drucke_passend(erzeuge_html, versuche, html_datei, pdf_datei)

    return Ergebnis(ausgabe, html_datei, txt_datei, pdf_datei if pdf_ok else None, xlsx_datei, docx_datei,
                    meldung, seiten, zoom, gesamt, aufgefuehrt(baum))


def seiten_text(e: Ergebnis) -> str:
    groesse = f", Schrift auf {e.zoom:.0%} verkleinert" if e.zoom < 1 else ""
    return ("1 Seite" if e.seiten <= 1 else f"{e.seiten} Seiten") + groesse


def main() -> int:
    cfg = einstellungen()
    try:
        e = erstelle(cfg)
    except OrganigrammFehler as fehler:
        print(f"\n{fehler}")
        return 1

    print(f"\nFertig. Gespeichert in:\n  {e.ausgabe}\n")
    if e.pdf_datei:
        print(f"  {e.pdf_datei.name}   -> zum Verschicken an die Mail anhängen ({seiten_text(e)})")
    print(f"  {e.html_datei.name}  -> öffnet im Browser, gekürzte Ordner lassen sich aufklappen")
    print(f"  {e.txt_datei.name}   -> Text kann direkt in eine Mail kopiert werden")
    if e.xlsx_datei:
        print(f"  {e.xlsx_datei.name}  -> Tabelle für Excel, alle Ordner, zum Filtern und Ergänzen")
    if e.docx_datei:
        print(f"  {e.docx_datei.name}  -> Tabelle für Word, zum Austeilen")
    if cfg.pdf and not e.pdf_datei:
        print(f"\nPDF konnte nicht automatisch erstellt werden: {e.pdf_meldung}")
        print("So geht es von Hand: HTML-Datei öffnen, Strg+P drücken, 'Als PDF speichern' wählen.")

    if cfg.oeffnen:
        oeffne(e.pdf_datei or e.html_datei)
    return 0


if __name__ == "__main__":
    per_doppelklick = len(sys.argv) == 1
    try:
        code = main()
    except KeyboardInterrupt:
        code = 1
    except Exception as fehler:  # damit das Fenster bei Doppelklick nicht einfach verschwindet
        import traceback
        traceback.print_exc()
        print(f"\nFEHLER: {fehler}")
        code = 1
    if per_doppelklick and IST_WINDOWS:
        try:
            input("\nEnter drücken zum Schließen ...")
        except EOFError:
            pass
    sys.exit(code)
