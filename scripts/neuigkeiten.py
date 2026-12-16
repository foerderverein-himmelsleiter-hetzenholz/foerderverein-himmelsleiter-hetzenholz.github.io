#!/usr/bin/env python3
"""Neuigkeiten und letzte Projekte aus SharePoint in die Webseite übernehmen.

Quelle ist die Liste "Projektübersicht" auf der SharePoint-Website "Projekte":
  - Neuigkeiten:          "Webseite: Neuigkeit" ist Ankündigung, Helfer gesucht oder Zwischeninfo,
                          "Webseite: freigegeben" ist Ja, das Projekt ist nicht abgeschlossen
                          und "anzeigen bis" ist nicht vorbei.
  - Unsere letzten Projekte: Projektstatus "Abgeschlossen" und Veröffentlichung "Öffentlich"
                          (die neuesten 5).
  - Seite /helfen:        Helferbedarf (Schichten, Zielzahlen, Spenden) aller Projekte mit
                          "Helferliste veröffentlichen" = Ja. Öffentlich erscheinen nur Zahlen,
                          der selbst gewählte Alias und bei Spenden die Bemerkung – nie Namen
                          oder Kontaktdaten (diese Spalten werden gar nicht erst abgerufen).
  - Seite /meinung:       "Rückmeldung einholen" ist Ja, das Startdatum ist erreicht und
                          "Rückmeldung möglich bis" (leer = Enddatum + 4 Wochen) ist nicht vorbei.
                          Jedes Projekt bekommt einen Knopf zum vorausgefüllten Forms-Formular.

Das Skript schreibt nur die markierten Bereiche in index.html neu und legt die Plakate
in img/auto/ ab. Die Freigabe erfolgt in SharePoint; der GitHub-Ablauf veröffentlicht direkt.

Aufruf in GitHub (Zugangsdaten als Secrets):
    python scripts/neuigkeiten.py
Lokaler Test ohne SharePoint:
    python scripts/neuigkeiten.py --beispiel scripts/beispiel.json
"""
import argparse
import datetime as dt
import hashlib
import html
import io
import json
import os
import re
import sys
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path
from zoneinfo import ZoneInfo

SITE_HOST = "himmelsleiterhetzenholz.sharepoint.com"
SITE_PATH = "/sites/Projekte"
LIST_ID = "a55e3ef5-87ea-4a9b-b88f-3f481f32ee09"  # Projektübersicht
MAX_NEUIGKEITEN = 6
MAX_PROJEKTE = 5
ARTEN = ("Ankündigung", "Helfer gesucht", "Zwischeninfo")
FELDER = ("Title,WebseiteTitel,Projektstatus,Veroeffentlichung,Webseite,WebseiteFreigegeben,WebseiteBis,Webtext,Webtermine,"
          "Webplakat,Enddatum,Projektergebnis,Kurzbeschreibung,Startdatum,Rueckmeldung,RueckmeldungBis,HelferlisteAktiv")
LIST_BEDARF = "7caf3f12-6671-4346-83cd-d21e3156dd0a"   # Helferbedarf
LIST_EINTRAG = "d8cdb4df-e455-44d5-9392-899ffbc7f3fc"  # Helfereintragungen
FELDER_BEDARF = "Title,ProjektLookupId,Art,Benoetigt,Beginn,Ende,Hinweis"
FELDER_EINTRAG = "Alias,Status,BedarfLookupId,Anzahl,Bemerkung"  # bewusst ohne Name und Kontakt
HELFEN_VORLAGE = os.environ.get("HELFEN_VORLAGE") or (
    "https://forms.cloud.microsoft/Pages/ResponsePage.aspx?id=CBlcSq2NXk-D36NnxmcDqjjvXQ2fmlNEv_NHnY39w1BURFMxRjcxNVpRT0lVM01aSTlMMzlYNEFXQi4u"
    "&r988e48b176754945b46492fa79e3caaf=BEDARF")

# Vorausgefüllter Link des Forms-Formulars "Eure Meinung zählt". In Forms bei der Frage
# "Projekt" den Text PROJEKT eintragen, den vorausgefüllten Link erzeugen und hier einsetzen.
# Leer = die Seite /meinung zeigt "Gerade läuft keine Umfrage".
FORMS_VORLAGE = os.environ.get("FORMS_VORLAGE") or (
    "https://forms.cloud.microsoft/Pages/ResponsePage.aspx?id=CBlcSq2NXk-D36NnxmcDqjjvXQ2fmlNEv_NHnY39w1BURjU3NE5LWElVMjdBMkQ0SFlZTlNYVlFXQS4u"
    "&ra9b10422b98a4845971df7a1137d8a13=PROJEKT")
PLATZHALTER = "PROJEKT"
RUECKMELDUNG_TAGE = 28

WURZEL = Path(__file__).resolve().parent.parent
SEITE = WURZEL / "index.html"
MEINUNG = WURZEL / "meinung" / "index.html"
HELFEN = WURZEL / "helfen" / "index.html"
BILDER = WURZEL / "img" / "auto"
BERLIN = ZoneInfo("Europe/Berlin")


# ---------- SharePoint (Microsoft Graph) ----------

def _anfrage(url, token=None, daten=None, roh=False):
    kopf = {"Accept": "application/json"}
    if token:
        kopf["Authorization"] = "Bearer " + token
    if daten is not None:
        daten = urllib.parse.urlencode(daten).encode()
    try:
        with urllib.request.urlopen(urllib.request.Request(url, data=daten, headers=kopf), timeout=60) as r:
            inhalt = r.read()
    except urllib.error.HTTPError as fehler:
        try:
            info = json.loads(fehler.read())
            grund = info.get("error_description") or info.get("error", {}).get("message") or info
        except Exception:
            grund = ""
        ziel = url.split("?")[0]
        sys.exit(f"Fehler {fehler.code} bei {ziel}: {str(grund).splitlines()[0] if grund else ''}")
    return inhalt if roh else json.loads(inhalt)


class SharePoint:
    def __init__(self):
        fehlt = [n for n in ("TENANT_ID", "CLIENT_ID", "CLIENT_SECRET") if not os.environ.get(n)]
        if fehlt:
            sys.exit("Fehlende Zugangsdaten: " + ", ".join(fehlt))
        self.token = _anfrage(
            f"https://login.microsoftonline.com/{os.environ['TENANT_ID']}/oauth2/v2.0/token",
            daten={"grant_type": "client_credentials", "client_id": os.environ["CLIENT_ID"],
                   "client_secret": os.environ["CLIENT_SECRET"],
                   "scope": "https://graph.microsoft.com/.default"})["access_token"]
        self.site = self.graph(f"/sites/{SITE_HOST}:{SITE_PATH}")["id"]
        self._laufwerke = None

    def graph(self, pfad, roh=False):
        url = pfad if pfad.startswith("https://") else "https://graph.microsoft.com/v1.0" + pfad
        return _anfrage(url, self.token, roh=roh)

    def eintraege(self):
        return self.liste(LIST_ID, FELDER)

    def liste(self, liste, felder):
        url = (f"/sites/{self.site}/lists/{liste}/items"
               f"?$top=200&$expand=fields($select={felder})")
        while url:
            antwort = self.graph(url)
            for e in antwort["value"]:
                felder = e["fields"]
                felder["ID"] = int(e["id"])
                felder.setdefault("Modified", e.get("lastModifiedDateTime"))
                yield felder
            url = antwort.get("@odata.nextLink")

    def bild(self, wert):
        """Lädt das Bild einer Bildspalte. wert ist JSON-Text oder Objekt."""
        info = json.loads(wert) if isinstance(wert, str) else wert
        if "serverRelativeUrl" not in info:
            raise ValueError("Bild liegt als Listen-Anlage vor und ist für die Webseite nicht lesbar. "
                             "In der Projektübersicht müssen Anlagen deaktiviert sein, dann das Bild neu hochladen.")
        adresse = info.get("serverUrl", "https://" + SITE_HOST) + info["serverRelativeUrl"]
        if self._laufwerke is None:
            self._laufwerke = self.graph(f"/sites/{self.site}/drives?$select=id,webUrl")["value"]
        for lw in sorted(self._laufwerke, key=lambda l: -len(l["webUrl"])):
            basis = urllib.parse.unquote(lw["webUrl"]).rstrip("/") + "/"
            if adresse.startswith(basis):
                rest = urllib.parse.quote(adresse[len(basis):])
                return self.graph(f"/drives/{lw['id']}/root:/{rest}:/content", roh=True)
        kennung = "u!" + __import__("base64").urlsafe_b64encode(adresse.encode()).decode().rstrip("=")
        return self.graph(f"/shares/{kennung}/driveItem/content", roh=True)


class Beispiel:
    """Lokaler Test: Einträge aus einer JSON-Datei, Bilder aus dem Repository."""
    def __init__(self, datei):
        self.daten = json.loads(Path(datei).read_text(encoding="utf-8"))

    def eintraege(self):
        return iter(self.daten if isinstance(self.daten, list) else self.daten["projekte"])

    def liste(self, liste, felder):
        if isinstance(self.daten, list):
            return iter([])
        return iter(self.daten["bedarf"] if liste == LIST_BEDARF else self.daten["eintragungen"])

    def bild(self, wert):
        return (WURZEL / wert).read_bytes()


# ---------- Auswahl ----------

def datum(wert):
    if not wert:
        return None
    return dt.datetime.fromisoformat(wert.replace("Z", "+00:00")).astimezone(BERLIN).date()


def auswahl(eintraege, heute):
    neu, fertig = [], []
    for e in eintraege:
        status = e.get("Projektstatus") or ""
        if status == "Abgeschlossen" and e.get("Veroeffentlichung") == "Öffentlich":
            fertig.append(e)
        elif (status not in ("Abgeschlossen", "Archiviert") and e.get("Webseite") in ARTEN
              and e.get("WebseiteFreigegeben") is True):
            bis = datum(e.get("WebseiteBis"))
            if bis is None or bis >= heute:
                neu.append(e)
    neu.sort(key=lambda e: (datum(e.get("WebseiteBis")) or dt.date.max, e["ID"]))
    fertig.sort(key=lambda e: (e.get("Enddatum") or e.get("Modified") or "", e["ID"]), reverse=True)
    return neu[:MAX_NEUIGKEITEN], fertig[:MAX_PROJEKTE]


# ---------- Bilder ----------

def plakat_speichern(quelle, e, inhalt):
    """Speichert Plakat groß (max. 1600 px) und klein (640 px breit). Name enthält eine Prüfsumme,
    damit unveränderte Plakate nicht bei jedem Lauf neu geschrieben werden."""
    from PIL import Image, ImageOps

    pruef = hashlib.sha256(inhalt).hexdigest()[:10]
    name = f"{e['ID']}-{pruef}"
    gross, klein = BILDER / f"{name}.jpg", BILDER / f"{name}-klein.jpg"
    if not (gross.exists() and klein.exists()):
        BILDER.mkdir(parents=True, exist_ok=True)
        bild = ImageOps.exif_transpose(Image.open(io.BytesIO(inhalt)))
        if bild.mode != "RGB":
            grund = Image.new("RGB", bild.size, "white")
            grund.paste(bild, mask=bild.convert("RGBA").split()[-1])
            bild = grund
        g = bild.copy()
        g.thumbnail((1600, 1600))
        g.save(gross, "JPEG", quality=85, optimize=True, progressive=True)
        k = bild.copy()
        k.thumbnail((640, 10000))
        k.save(klein, "JPEG", quality=82, optimize=True, progressive=True)
    with Image.open(klein) as k:
        breite, hoehe = k.size
    return {"gross": f"img/auto/{gross.name}", "klein": f"img/auto/{klein.name}",
            "breite": breite, "hoehe": hoehe}


def plakat(quelle, e):
    if not e.get("Webplakat"):
        return None
    try:
        return plakat_speichern(quelle, e, quelle.bild(e["Webplakat"]))
    except Exception as fehler:  # ein kaputtes Bild soll nicht die ganze Seite blockieren
        print(f"Plakat für {e.get('Title')} (ID {e['ID']}) nicht geladen: {fehler}", file=sys.stderr)
        return None


# ---------- HTML ----------

def titel(e):
    """Überschrift für die Webseite: "Webseite: Überschrift", sonst Projektname."""
    return (e.get("WebseiteTitel") or "").strip() or e.get("Title") or ""


def esc(t):
    return html.escape(t or "", quote=True)


def ohne_html(t):
    t = re.sub(r"<(br|/p|/li|/div)[^>]*>", "\n", t or "", flags=re.I)
    return html.unescape(re.sub(r"<[^>]+>", "", t)).strip()


def absaetze(text, einrueck):
    teile = [t.strip() for t in re.split(r"\n\s*\n", (text or "").replace("\r", "")) if t.strip()]
    return "".join(f"\n{einrueck}<p>{esc(t).replace(chr(10), '<br>')}</p>" for t in teile)


def termine(text, einrueck):
    zeilen = [z.strip() for z in (text or "").splitlines() if z.strip()]
    if not zeilen:
        return ""
    teile = []
    for z in zeilen[:4]:
        fett, _, rest = z.partition("|")
        teile.append(f'<div class="termin"><b>{esc(fett.strip())}</b>{esc(rest.strip())}</div>')
    innen = "".join(f"\n{einrueck}  {t}" for t in teile)
    return f'\n{einrueck}<div class="termine">{innen}\n{einrueck}</div>'


def plakat_html(p, titel, einrueck, lazy):
    if not p:
        return ""
    laden = ' loading="lazy"' if lazy else ""
    return (f'\n{einrueck}<a class="plakat" href="{p["gross"]}" target="_blank" rel="noopener">'
            f'<img src="{p["klein"]}" alt="Plakat: {esc(titel)}" width="{p["breite"]}" '
            f'height="{p["hoehe"]}"{laden}></a>')


def neuigkeiten_html(quelle, liste):
    e6 = " " * 6
    if not liste:
        return f'\n{e6}<p class="leise">Gerade stehen keine Termine an. Schau bald wieder vorbei.</p>\n'
    teile = []
    for e in liste:
        p = plakat(quelle, e)
        klasse = "aktuell" if p else "aktuell ohne-plakat"
        teile.append(
            f'\n{e6}<article class="{klasse}">'
            f'{plakat_html(p, titel(e), e6 + "  ", False)}'
            f'\n{e6}  <div class="aktuell-text">'
            f'\n{e6}    <p class="art">{esc(e["Webseite"])}</p>'
            f'\n{e6}    <h3>{esc(titel(e))}</h3>'
            f'{termine(e.get("Webtermine"), e6 + "    ")}'
            f'{absaetze(e.get("Webtext"), e6 + "    ")}'
            f'\n{e6}  </div>'
            f'\n{e6}</article>')
    return "".join(teile) + "\n"


def kurz(text, laenge=280):
    text = re.sub(r"\s+", " ", text).strip()
    if len(text) <= laenge:
        return text
    return text[:laenge].rsplit(" ", 1)[0].rstrip(",;:-") + " …"


def projekte_html(quelle, liste):
    if not liste:
        return "\n"
    e4 = " " * 4
    karten = []
    for e in liste:
        p = plakat(quelle, e)
        text = e.get("Webtext") or ohne_html(e.get("Projektergebnis")) or ohne_html(e.get("Kurzbeschreibung"))
        jahr = (datum(e.get("Enddatum")) or datum(e.get("Modified")) or dt.date.today()).year
        karten.append(
            f'\n{e4}  <li class="rueck-karte">'
            f'{plakat_html(p, titel(e), e4 + "    ", True)}'
            f'\n{e4}    <p class="art">Abgeschlossen {jahr}</p>'
            f'\n{e4}    <h4>{esc(titel(e))}</h4>'
            f'\n{e4}    <p>{esc(kurz(text))}</p>'
            f'\n{e4}  </li>')
    return (f'\n{e4}<h3 class="unterkopf">Unsere letzten Projekte</h3>'
            f'\n{e4}<ul class="rueckblick">{"".join(karten)}\n{e4}</ul>\n')


MONATE = ("Januar", "Februar", "März", "April", "Mai", "Juni", "Juli", "August",
          "September", "Oktober", "November", "Dezember")


def umfragen(eintraege, heute):
    """Projekte, zu denen gerade Rückmeldungen gesammelt werden."""
    offen = []
    for e in eintraege:
        if e.get("Rueckmeldung") is not True:
            continue
        start, ende = datum(e.get("Startdatum")), datum(e.get("Enddatum")) or datum(e.get("Startdatum"))
        bis = datum(e.get("RueckmeldungBis")) or (ende + dt.timedelta(days=RUECKMELDUNG_TAGE) if ende else None)
        if (start is None or start <= heute) and (bis is None or bis >= heute):
            offen.append(e)
    offen.sort(key=lambda e: (e.get("Startdatum") or "", e["ID"]), reverse=True)
    return offen


def forms_link(e):
    teile = FORMS_VORLAGE.split(PLATZHALTER)
    if len(teile) != 2:
        return None
    return teile[0] + urllib.parse.quote(e.get("Title") or "") + teile[1]


def umfragen_html(liste):
    e4 = " " * 4
    knoepfe = []
    for e in liste:
        link = forms_link(e)
        if not link:
            continue
        tag = datum(e.get("Startdatum")) or datum(e.get("Enddatum"))
        wann = f"{tag.day}. {MONATE[tag.month - 1]} {tag.year}" if tag else ""
        knoepfe.append(
            f'\n{e4}<a class="umfrage" data-id="{e["ID"]}" href="{esc(link)}">'
            f'<b>{esc(e.get("Title"))}</b><span>{esc(wann)}</span></a>')
    if not knoepfe:
        return f'\n{e4}<p class="keine">Gerade läuft keine Umfrage. Danke für Dein Interesse!</p>\n'
    return "".join(knoepfe) + "\n"


# ---------- Helfen & Spenden ----------

WOCHENTAGE = ("Mo", "Di", "Mi", "Do", "Fr", "Sa", "So")


def zeitpunkt(wert):
    if not wert:
        return None
    return dt.datetime.fromisoformat(wert.replace("Z", "+00:00")).astimezone(BERLIN)


def zeitraum(b):
    an, ab = zeitpunkt(b.get("Beginn")), zeitpunkt(b.get("Ende"))
    if not an:
        return ""
    text = f"{WOCHENTAGE[an.weekday()]}, {an.day}. {MONATE[an.month - 1]}"
    if an.hour or an.minute:
        text += f" · {an:%H:%M}"
        if ab and ab.date() == an.date():
            text += f"–{ab:%H:%M}"
        text += " Uhr"
    return text


def helferlisten(projekte, bedarfe, eintragungen, jetzt):
    """Projekte mit veröffentlichter Helferliste und ihren noch offenen Bedarfen."""
    aktiv = {e["ID"]: e for e in projekte if e.get("HelferlisteAktiv") is True
             and (e.get("Projektstatus") or "") not in ("Abgeschlossen", "Archiviert")}
    zusagen = {}
    for z in eintragungen:
        if z.get("Status", "Bestätigt") in ("Bestätigt", None) and z.get("BedarfLookupId"):
            zusagen.setdefault(int(z["BedarfLookupId"]), []).append(z)
    listen = {}
    for b in bedarfe:
        pid = int(b.get("ProjektLookupId") or 0)
        if pid not in aktiv:
            continue
        ende = zeitpunkt(b.get("Ende")) or zeitpunkt(b.get("Beginn"))
        if ende and ende < jetzt:
            continue
        b["zusagen"] = zusagen.get(b["ID"], [])
        listen.setdefault(pid, []).append(b)
    ergebnis = []
    for pid, liste in listen.items():
        liste.sort(key=lambda b: (b.get("Beginn") or "9999", b.get("Title") or ""))
        ergebnis.append((aktiv[pid], liste))
    ergebnis.sort(key=lambda p: (p[0].get("Startdatum") or "9999", p[0]["ID"]))
    return ergebnis


def helfen_link(projekt, b):
    teile = HELFEN_VORLAGE.split("BEDARF")
    if len(teile) != 2:
        return None
    wann = zeitraum(b)
    text = f"#{b['ID']} · {projekt.get('Title') or ''} · {b.get('Title') or ''}" + (f" · {wann}" if wann else "")
    return teile[0] + urllib.parse.quote(text) + teile[1]


def bedarf_html(projekt, b, e):
    art = b.get("Art") or "Schicht"
    ziel = int(b.get("Benoetigt") or 0)
    belegt = sum(int(z.get("Anzahl") or 1) for z in b["zusagen"]) if art != "Schicht" else len(b["zusagen"])
    voll = art == "Schicht" and ziel and belegt >= ziel
    namen = []
    for z in b["zusagen"]:
        n = (z.get("Alias") or "").strip() or "vergeben"
        if art != "Schicht" and (z.get("Bemerkung") or "").strip():
            n += f" ({z['Bemerkung'].strip()[:60]})"
        namen.append(f'<li>{esc(n)}</li>')
    if art == "Freie Spende" or not ziel:
        stand = f"{belegt} Zusage{'n' if belegt != 1 else ''}" if belegt else "Noch keine Zusagen"
        balken = ""
    else:
        prozent = min(100, round(100 * belegt / ziel))
        stand = (f"{belegt} von {ziel} " + ("Plätzen belegt" if art == "Schicht" else "zugesagt")
                 + (" – Ziel erreicht, danke!" if belegt >= ziel and art != "Schicht" else ""))
        balken = f'<div class="balken" aria-hidden="true"><span style="width:{prozent}%"></span></div>'
    knopf = {"Schicht": "Ich übernehme die Schicht", "Anzahl": "Ich bringe etwas mit",
             "Freie Spende": "Ich bringe etwas mit"}.get(art, "Ich mache mit")
    if voll:
        knopf = "Voll – auf die Warteliste"
    link = helfen_link(projekt, b)
    wann = zeitraum(b)
    return (f'\n{e}<article class="bedarf{" voll" if voll else ""}">'
            f'\n{e}  <div class="kopf"><h3>{esc(b.get("Title"))}</h3>'
            + (f'<p class="wann">{esc(wann)}</p>' if wann else "") + '</div>'
            + (f'\n{e}  <p class="hinweis">{esc(b.get("Hinweis"))}</p>' if b.get("Hinweis") else "")
            + f'\n{e}  {balken}<p class="stand">{esc(stand)}</p>'
            + (f'\n{e}  <ul class="namen">{"".join(namen)}</ul>' if namen else "")
            + (f'\n{e}  <a class="mitmachen" href="{esc(link)}">{esc(knopf)}</a>' if link else "")
            + f'\n{e}</article>')


def helfen_html(listen):
    e4 = " " * 4
    if not listen:
        return f'\n{e4}<p class="keine">Gerade suchen wir keine Helfer. Danke für Dein Interesse!</p>\n'
    teile = []
    for projekt, liste in listen:
        tag = datum(projekt.get("Startdatum"))
        wann = f"{tag.day}. {MONATE[tag.month - 1]} {tag.year}" if tag else ""
        karten = "".join(bedarf_html(projekt, b, e4 + "    ") for b in liste)
        teile.append(f'\n{e4}<section class="projekt" data-id="{projekt["ID"]}">'
                     f'\n{e4}  <h2>{esc(titel(projekt))}</h2>' + (f'<p class="datum">{esc(wann)}</p>' if wann else "")
                     + f'\n{e4}  <div class="bedarfe">{karten}\n{e4}  </div>\n{e4}</section>')
    return "".join(teile) + "\n"


def einsetzen(seite, name, inhalt):
    muster = re.compile(rf"(<!-- AUTO:{name} START[^>]*-->).*?(\s*<!-- AUTO:{name} ENDE -->)", re.S)
    if not muster.search(seite):
        sys.exit(f"Markierung AUTO:{name} fehlt")
    return muster.sub(lambda m: m.group(1) + inhalt.rstrip("\n") + m.group(2), seite, count=1)


def main():
    teil = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    teil.add_argument("--beispiel", help="JSON-Datei statt SharePoint (lokaler Test)")
    teil.add_argument("--heute", help="Datum für den Test, z. B. 2026-11-09")
    arg = teil.parse_args()

    quelle = Beispiel(arg.beispiel) if arg.beispiel else SharePoint()
    heute = dt.date.fromisoformat(arg.heute) if arg.heute else dt.datetime.now(BERLIN).date()
    alle = list(quelle.eintraege())
    neu, fertig = auswahl(alle, heute)

    vorher = set(BILDER.glob("*.jpg")) if BILDER.exists() else set()
    seite = SEITE.read_text(encoding="utf-8")
    seite = einsetzen(seite, "NEUIGKEITEN", neuigkeiten_html(quelle, neu))
    seite = einsetzen(seite, "PROJEKTE", projekte_html(quelle, fertig))
    SEITE.write_text(seite, encoding="utf-8")

    offen = umfragen(alle, heute)
    meinung = einsetzen(MEINUNG.read_text(encoding="utf-8"), "MEINUNG", umfragen_html(offen))
    MEINUNG.write_text(meinung, encoding="utf-8")

    jetzt = (dt.datetime.combine(heute, dt.time(0), BERLIN) if arg.heute else dt.datetime.now(BERLIN))
    listen = helferlisten(alle, list(quelle.liste(LIST_BEDARF, FELDER_BEDARF)),
                          list(quelle.liste(LIST_EINTRAG, FELDER_EINTRAG)), jetzt)
    helfen = einsetzen(HELFEN.read_text(encoding="utf-8"), "HELFEN", helfen_html(listen))
    HELFEN.write_text(helfen, encoding="utf-8")

    genutzt = set(re.findall(r'img/auto/([^"]+\.jpg)', seite))
    for datei in vorher:
        if datei.name not in genutzt:
            datei.unlink()
    print(f"{len(neu)} Neuigkeiten, {len(fertig)} abgeschlossene Projekte, {len(offen)} offene Umfragen, {len(listen)} Helferlisten eingetragen."
          + ("" if FORMS_VORLAGE else " (Forms-Link noch nicht hinterlegt)"))


if __name__ == "__main__":
    main()
