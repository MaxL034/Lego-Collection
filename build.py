"""Liest sammlung.xlsx, holt die günstigsten deutschen Angebote von BrickLink und baut den Ordner site/."""
import json
import os
import shutil
import time
from datetime import datetime, timedelta, timezone
from pathlib import Path

import openpyxl

SCHLUESSEL = ["BL_CONSUMER_KEY", "BL_CONSUMER_SECRET", "BL_TOKEN", "BL_TOKEN_SECRET"]
BASIS = "https://api.bricklink.com/api/store/v1"
# Schriftfarbe des Namens in der Excel -> Kategorie
KATEGORIEN = {"FF00B0F0": "Clones", "FF00B050": "Jedi", "FFFF3300": "Imperium / Sith",
              "FF7030A0": "Rebels", 5: "Separatisten", 7: "Separatisten", "FFFFC000": "Separatisten"}


def farbe(c):
    if c is None:
        return None
    return c.rgb if c.type == "rgb" else c.theme


# Füllfarben in Spalte B, die eine Ebene markieren (RGB oder Designfarbe)
GRUEN = {"FF92D050", "FF00B050", 9}
BLAU = {"FF0070C0", "FF00B0F0", "FF002060", "FF4472C4", "FF5B9BD5", 4, 8}


def excel_lesen(datei="sammlung.xlsx"):
    blatt = openpyxl.load_workbook(datei, data_only=True).worksheets[0]
    figuren = []
    ebene = 1                                       # Vitrinen-Ebene
    for r in range(6, blatt.max_row + 1):           # Zeile 5 ist die Kopfzeile
        zelle = blatt[f"B{r}"]
        markierung = farbe(zelle.fill.fgColor) if zelle.fill.fill_type else None
        if markierung in GRUEN:                     # grüne Zeile: ab hier mittlere Ebene
            ebene = max(ebene, 2)
        nummer = blatt[f"C{r}"].value
        if not nummer:
            if markierung in BLAU:                  # leere blaue Trennzeile: ab hier unten
                ebene = 3
            continue
        satz = blatt[f"D{r}"]
        fuellung = farbe(satz.fill.fgColor) if satz.fill.fill_type else None
        status = "own" if fuellung in (7, "FFFFE699") else "only" if fuellung == 9 else ""
        zustand = " ".join(str(blatt[f"E{r}"].value or "New").split())
        preis = blatt[f"F{r}"].value
        figuren.append({
            "id": str(nummer).strip(),
            "name": str(blatt[f"B{r}"].value or "").strip(),
            "set": "" if satz.value is None else str(satz.value).strip(),
            "status": status,
            "cond": "U" if zustand.startswith("Used") else "N",
            "note": zustand.split("-", 1)[1].strip() if "-" in zustand else "",
            "price": round(float(preis), 2) if isinstance(preis, (int, float)) else 0,
            "cat": KATEGORIEN.get(farbe(blatt[f"B{r}"].font.color), "Sonstige"),
            "src": "excel",
            "level": ebene,
        })
        if markierung in BLAU:                      # blau markierte Figur: letzte der mittleren Ebene
            ebene = 3
    if ebene < 3:
        print("::warning::Keine blaue Markierung in Spalte B gefunden, die unterste Ebene fehlt.")
    return figuren


def vor_tagen(tage):
    return (datetime.now(timezone.utc).date() - timedelta(days=tage)).isoformat()


def preise_holen(figuren, cache):
    """Ergänzt den Cache um aktuelle Preise. Gibt True zurück, wenn etwas abgefragt wurde."""
    werte = [os.environ.get(n, "").strip() for n in SCHLUESSEL]
    if not all(werte):
        print("::warning::Keine BrickLink-Schlüssel hinterlegt, es gelten die Excel-Preise.")
        return False

    import requests
    from requests_oauthlib import OAuth1
    sitzung = requests.Session()
    sitzung.auth = OAuth1(*werte)
    erfolge = fehler = 0

    for f in figuren:
        try:
            antwort = sitzung.get(
                f"{BASIS}/items/minifig/{f['id']}/price", timeout=30,
                params={"guide_type": "stock",      # aktuelle Angebote
                        "country_code": "DE",       # nur Händler in Deutschland
                        "new_or_used": f["cond"], "currency_code": "EUR", "vat": "Y"}).json()
            code = antwort["meta"]["code"]
            if code in (401, 403, 429):
                print(f"::warning::Abbruch durch BrickLink: {antwort['meta'].get('message')} "
                      f"{antwort['meta'].get('description')}")
                break
            if code != 200:
                raise ValueError(antwort["meta"].get("description"))
            daten = antwort["data"]
            preis = round(float(daten["min_price"]), 2) if daten["total_quantity"] else None
            schluessel = f"{f['id']}|{f['cond']}"
            verlauf = cache.get(schluessel, {}).get("history", {})
            if preis is not None:
                verlauf[vor_tagen(0)] = preis       # ein Wert pro Tag
            cache[schluessel] = {"price": preis,
                                 "history": {t: p for t, p in verlauf.items() if t >= vor_tagen(45)}}
            erfolge += 1
        except Exception as e:      # eine einzelne Figur darf den Lauf nicht stoppen
            fehler += 1
            print("Fehler bei", f["id"], e)
        time.sleep(0.3)
    print(f"{erfolge} Preise abgefragt, {fehler} Fehler.")
    return erfolge > 0


def verlauf_ergaenzen(figuren, stand, neu_abgefragt):
    """Speichert den Gesamtwert der Sammlung bei jeder Preisabfrage mit Uhrzeit."""
    verlauf = stand.setdefault("verlauf", {})
    preise = stand["prices"]
    eintraege = [(f, preise.get(f"{f['id']}|{f['cond']}") or {}) for f in figuren]
    # Tage, für die nur die Einzelverläufe vorliegen, einmalig nachrechnen
    vorhanden = {t[:10] for t in verlauf}
    for tag in sorted({t for _, e in eintraege for t in e.get("history", {})} - vorhanden):
        summe = 0
        for f, e in eintraege:
            h = e.get("history", {})
            if h and e.get("price") is not None:
                frueher = [t for t in h if t <= tag]
                summe += h[max(frueher) if frueher else min(h)]
            else:
                summe += f["price"]
        verlauf[tag] = {"w": round(summe, 2), "n": len(figuren)}
    if neu_abgefragt:       # f["price"] enthält hier schon den aktuellen Preis
        verlauf.pop(vor_tagen(0), None)     # reiner Tageswert von heute wird ersetzt
        verlauf[stand["updated"]] = {"w": round(sum(f["price"] for f in figuren), 2), "n": len(figuren)}
    # Älter als 90 Tage: nur den letzten Wert je Tag behalten, damit die Datei klein bleibt
    grenze, kurz, letzter = vor_tagen(90), {}, {}
    for t in sorted(verlauf):
        if t[:10] >= grenze:
            kurz[t] = verlauf[t]
        else:
            letzter[t[:10]] = t
    kurz.update({t: verlauf[t] for t in letzter.values()})
    stand["verlauf"] = dict(sorted(kurz.items()))


def main():
    figuren = excel_lesen()
    datei = Path("preise.json")
    stand = json.loads(datei.read_text()) if datei.exists() else {"updated": None, "prices": {}}
    neu_abgefragt = preise_holen(figuren, stand["prices"])
    if neu_abgefragt:
        stand["updated"] = datetime.now(timezone.utc).isoformat(timespec="seconds")

    for f in figuren:
        eintrag = stand["prices"].get(f"{f['id']}|{f['cond']}")
        if eintrag is None:
            continue
        if eintrag["price"] is None:
            f["src"] = "none"
        else:
            f["price"], f["src"] = eintrag["price"], "bl"
            verlauf = eintrag.get("history", {})
            if verlauf:     # Vergleich mit vor 30 Tagen, anfangs mit dem ältesten Wert
                alte = [t for t in verlauf if t <= vor_tagen(30)]
                seit = max(alte) if alte else min(verlauf)
                diff = round(eintrag["price"] - verlauf[seit], 2)
                if diff:
                    f["diff"], f["since"] = diff, seit

    verlauf_ergaenzen(figuren, stand, neu_abgefragt)
    datei.write_text(json.dumps(stand, separators=(",", ":")), encoding="utf-8")

    Path("site").mkdir(exist_ok=True)
    for name in ("index.html", "favicon.png", "apple-touch-icon.png"):
        shutil.copy(name, f"site/{name}")
    Path("site/data.json").write_text(
        json.dumps({"updated": stand["updated"], "figures": figuren, "verlauf": stand["verlauf"]}, ensure_ascii=False), encoding="utf-8")
    print(len(figuren), "Figuren in site/ geschrieben.")


if __name__ == "__main__":
    main()
