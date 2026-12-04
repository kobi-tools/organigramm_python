"""Überträgt einen Ordnerbaum per HTTPS an eine Ablage-Webansicht."""

import http.client
import json
import os
import ssl
from contextlib import closing
from pathlib import Path
from urllib.parse import urlsplit, urlunsplit


MAX_STRUKTUR = 8 * 1024 * 1024

# Was nach dem Veröffentlichen mit Regeln aus anderen Quellen passiert
MODI = {
    "fragen": "Immer fragen",
    "automatisch": "Automatisch übernehmen, wenn eindeutig",
    "aus": "Nicht anbieten",
}
# „Eindeutig“ heißt: der beste Vorschlag passt fast ganz, kein anderer passt nennenswert.
EINDEUTIG_AB = 95
ANDERE_BIS = 50


def server_adresse(text):
    text = text.strip()
    url = urlsplit(text if "://" in text else "https://" + text)
    if (url.scheme != "https" or not url.hostname or url.username is not None or
            url.query or url.fragment or url.port == 0 or
            any(c.isspace() or c == "\\" for c in text)):
        raise ValueError("Bitte eine HTTPS-Adresse eingeben, z. B. https://ablage.firma.local.")
    return urlunsplit((url.scheme, url.netloc, url.path.rstrip("/") + "/", "", ""))


def programm_ordner():
    return Path(os.environ.get("LOCALAPPDATA", Path.home() / ".config")) / "Ordner-Organigramm"


def ziel_datei():
    return programm_ordner() / "web-adresse"


def gespeichertes_ziel():
    try:
        return ziel_datei().read_text(encoding="utf-8").strip()
    except OSError:
        return ""


def einstellungen_laden():
    """{"modus": ..., "gemerkt": {"<adresse>|<quelle>": {"von": <quelle oder None>}}}"""
    try:
        daten = json.loads((programm_ordner() / "regeluebernahme.json").read_text(encoding="utf-8"))
        if not isinstance(daten, dict) or not isinstance(daten.get("gemerkt", {}), dict):
            raise ValueError
    except (OSError, ValueError):
        daten = {}
    modus = daten.get("modus")
    return {"modus": modus if modus in MODI else "fragen", "gemerkt": daten.get("gemerkt", {})}


def einstellungen_speichern(einstellungen):
    try:
        datei = programm_ordner() / "regeluebernahme.json"
        datei.parent.mkdir(parents=True, exist_ok=True)
        datei.write_text(json.dumps(einstellungen, ensure_ascii=False, indent=1), encoding="utf-8")
    except OSError:
        pass


def merk_schluessel(adresse, quelle):
    return f"{adresse}|{quelle}"


def entscheidung(vorschlaege, modus, gemerkt):
    """Liefert ("kopie", vorschlag), ("fragen", None) oder (None, None) für „nichts tun“."""
    if not vorschlaege or modus == "aus":
        return None, None
    if gemerkt is not None:
        if gemerkt.get("von") is None:
            return None, None
        vorschlag = next((v for v in vorschlaege if v["quelle"] == gemerkt["von"]), None)
        if vorschlag:
            return "kopie", vorschlag
    if modus == "automatisch":
        beste, *andere = vorschlaege
        if beste["quote"] >= EINDEUTIG_AB and all(v["quote"] < ANDERE_BIS for v in andere):
            return "kopie", beste
    return "fragen", None


def quellen_name(vorschlag):
    return vorschlag.get("pfad") or "Frühere Veröffentlichung (Pfad unbekannt)"


def quellen_zeile(vorschlag):
    """Text für die Auswahl. Passt nur ein Unterordner der Quelle oder gehört die Quelle
    hier zu einem Unterordner, nennt die zweite Zeile den Zusammenhang."""
    zeile = (f"{vorschlag.get('name') or quellen_name(vorschlag)}   ·   {vorschlag['quote']} % passend   ·   "
             f"{vorschlag['fuellbar']:,} Regeln für leere Ordner".replace(",", "."))
    return f"{zeile}\n{vorschlag['hinweis']}" if vorschlag.get("hinweis") else zeile


def vorschau(vorschlag, pfad):
    """Welcher Ordner welche Regel bekäme: Zeilen (Ordner, Regel) und die Zahl der Ordner,
    die nicht mehr in die Liste passen. pfad ist der veröffentlichte Ordner. Ältere Server
    liefern keine Vorschau."""
    wurzel = pfad.rstrip("\\/").replace("\\", "/").rpartition("/")[2] or pfad
    zeilen = [(eintrag["ordner"].replace("/", "\\") or f"{wurzel} (oberster Ordner)", eintrag["regel"])
              for eintrag in vorschlag.get("vorschau") or []]
    return zeilen, max(0, vorschlag["fuellbar"] - len(zeilen)) if zeilen else 0


def anfrage(ziel, schluessel, methode, pfad, daten, groesse=None):
    url = urlsplit(server_adresse(ziel))
    if not schluessel or not schluessel.isascii() or any(c.isspace() for c in schluessel):
        raise ValueError("Bitte den Veröffentlichungsschlüssel eingeben.")
    inhalt = json.dumps(daten, ensure_ascii=False).encode("utf-8")
    if groesse and len(inhalt) > groesse:
        raise ValueError("Der Baum ist zu groß. Wähle weniger Ebenen und versuche es erneut.")
    try:
        with closing(http.client.HTTPSConnection(url.hostname, url.port, timeout=45)) as server:
            server.request(methode, url.path + pfad, body=inhalt, headers={
                "Content-Type": "application/json",
                "Authorization": f"Bearer {schluessel}",
            })
            antwort = server.getresponse()
            status, roh = antwort.status, antwort.read(1024 * 1024)
    except ssl.SSLCertVerificationError as fehler:
        raise ValueError("Das HTTPS-Zertifikat der Ablage konnte nicht geprüft werden.") from fehler
    except (OSError, http.client.HTTPException) as fehler:
        raise ValueError("Die Ablage ist nicht erreichbar. Bitte prüfe Adresse und Verbindung.") from fehler
    if 300 <= status < 400:
        raise ValueError("Die Adresse leitet weiter. Gib die endgültige HTTPS-Adresse der Ablage ein.")
    try:
        ergebnis = json.loads(roh)
        if not isinstance(ergebnis, dict):
            raise ValueError
    except ValueError:
        ergebnis = {}
    return status, ergebnis


def veroeffentliche(ziel, schluessel, struktur):
    """Gibt (Adresse, Antwort des Servers) zurück. Die Antwort enthält Vorschläge für
    Regeln aus anderen Quellen, sofern der Server sie kennt."""
    ziel = server_adresse(ziel)
    status, antwort = anfrage(ziel, schluessel, "PUT", "api/struktur", struktur, MAX_STRUKTUR)
    if status == 401:
        raise ValueError("Der Veröffentlichungsschlüssel stimmt nicht.")
    if status in (404, 405):
        raise ValueError("Die Ablage nimmt keine Veröffentlichungen an. Prüfe die Adresse und Server-Einrichtung.")
    if status == 413:
        raise ValueError("Der Server meldet einen zu großen Baum. Wähle weniger Ebenen.")
    if status != 200 or antwort.get("veroeffentlicht") is not True:
        raise ValueError(f"Die Ablage hat den Baum nicht übernommen (HTTP {status}).")
    if not isinstance(antwort.get("vorschlaege"), list):
        antwort["vorschlaege"] = []   # ältere Server kennen keine Vorschläge
    try:
        datei = ziel_datei()
        datei.parent.mkdir(parents=True, exist_ok=True)
        datei.write_text(ziel, encoding="utf-8")
    except OSError:
        pass
    return ziel, antwort


def uebernehmen(ziel, schluessel, von, nach, art):
    """Kopiert (art="kopie") oder verknüpft (art="verknuepfen") Regeln auf dem Server."""
    status, antwort = anfrage(ziel, schluessel, "POST", "api/uebernahme",
                              {"von": von, "nach": nach, "art": art})
    if status == 200:
        return antwort
    if status == 401:
        raise ValueError("Der Veröffentlichungsschlüssel stimmt nicht.")
    raise ValueError(antwort.get("fehler") or f"Die Ablage hat die Regeln nicht übernommen (HTTP {status}).")
