#!/usr/bin/env python3
"""
Aggiunge la colonna "Social" al database delle scuole statali.
Per ogni scuola con sito web scarica la home page e cerca i link ai social
(Facebook, Instagram, YouTube, LinkedIn, X/Twitter, TikTok).

Uso (eseguire sul proprio computer, con connessione internet libera):
  python3 estrai_social.py --input scuole_statali_italia.xlsx --output scuole_statali_social.xlsx

Note:
- Ci vogliono ore per 48.000 siti: lo script salva un checkpoint ogni 500 scuole
  e può essere riavviato (riprende da dove si era fermato).
- Scarica solo la home page: i social non trovati lì restano vuoti.
"""
import argparse
import json
import os
import re
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from urllib.parse import urljoin, urlparse

import pandas as pd
import requests
from bs4 import BeautifulSoup

SOCIAL = {
    "Facebook": re.compile(r"(?:^|\.)facebook\.com/", re.I),
    "Instagram": re.compile(r"(?:^|\.)instagram\.com/", re.I),
    "YouTube": re.compile(r"(?:^|\.)(?:youtube\.com|youtu\.be)/", re.I),
    "LinkedIn": re.compile(r"(?:^|\.)linkedin\.com/", re.I),
    "X/Twitter": re.compile(r"(?:^|\.)(?:twitter\.com|x\.com)/", re.I),
    "TikTok": re.compile(r"(?:^|\.)tiktok\.com/", re.I),
}
# Pagine di condivisione o profili generici da escludere
ESCLUDI = re.compile(r"/(sharer|share|intent|plugins|tr\?|dialog)", re.I)

HEADERS = {"User-Agent": "Mozilla/5.0 (compatible; database-scuole/1.0)"}


def estrai_social(html, base_url):
    """Restituisce una lista di stringhe 'Piattaforma: URL' trovate nei link della pagina."""
    soup = BeautifulSoup(html, "html.parser")
    trovati = {}
    for a in soup.find_all("a", href=True):
        href = urljoin(base_url, a["href"].strip())
        if ESCLUDI.search(href):
            continue
        for nome, pattern in SOCIAL.items():
            if pattern.search(href) and nome not in trovati:
                if "profile.php" in href:
                    trovati[nome] = href.rstrip("/")
                else:
                    trovati[nome] = href.split("?")[0].rstrip("/")
    return [f"{k}: {v}" for k, v in trovati.items()]


def normalizza_url(sito):
    """Corregge gli errori di scrittura più comuni nei dati del MIM."""
    s = (sito or "").strip()
    if not s or s.lower() == "non disponibile":
        return None
    # Domini di posta certificata (PEC) non sono siti web
    if ".pec." in s.lower():
        return None
    # "https//sito" e "http//sito" senza i due punti
    s = re.sub(r"^(https?)//+", r"\1://", s, flags=re.I)
    if not re.match(r"^https?://", s, flags=re.I):
        s = "https://" + s.lstrip("/")
    return s if urlparse(s).netloc else None


def scarica_e_cerca(sito):
    url = normalizza_url(sito)
    if not url:
        return ""
    try:
        r = requests.get(url, headers=HEADERS, timeout=15, allow_redirects=True)
        if r.status_code != 200:
            return f"ERRORE HTTP {r.status_code}"
        return " | ".join(estrai_social(r.text, r.url))
    except requests.exceptions.ConnectTimeout:
        return "ERRORE: timeout di connessione"
    except requests.exceptions.ReadTimeout:
        return "ERRORE: timeout di lettura"
    except requests.exceptions.SSLError as e:
        return f"ERRORE SSL: {str(e)[:150]}"
    except requests.exceptions.ConnectionError as e:
        return f"ERRORE CONNESSIONE: {str(e)[:200]}"
    except requests.RequestException as e:
        return f"ERRORE: {type(e).__name__}: {str(e)[:150]}"


def carica_correzioni(percorso):
    """Legge correzioni_siti.csv (separatore ';') -> {codice: url}. Ignora righe senza URL."""
    if not percorso or not os.path.exists(percorso):
        return {}
    c = pd.read_csv(percorso, sep=";", dtype=str).fillna("")
    return {r["CODICESCUOLA"].strip(): r["URL_CORRETTO"].strip()
            for _, r in c.iterrows() if r["CODICESCUOLA"].strip() and r["URL_CORRETTO"].strip()}


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--input", required=True, help="xlsx con il foglio 'Tutte le scuole'")
    p.add_argument("--output", default="scuole_statali_social.xlsx")
    p.add_argument("--checkpoint", default="social_checkpoint.json")
    p.add_argument("--workers", type=int, default=16)
    p.add_argument("--correzioni", default="data/correzioni_siti.csv",
                   help="CSV con CODICESCUOLA;URL_CORRETTO che sostituisce il sito del MIM")
    p.add_argument("--limit", type=int, default=0,
                   help="Elabora solo le prime N scuole (0 = tutte). Utile per il test.")
    a = p.parse_args()
    for percorso in (a.output, a.checkpoint):
        cartella = os.path.dirname(os.path.abspath(percorso))
        os.makedirs(cartella, exist_ok=True)

    df = pd.read_excel(a.input, sheet_name="Tutte le scuole", dtype=str).fillna("")
    if a.limit:
        df = df.head(a.limit).copy()
        print(f"Modalità test: prime {len(df)} scuole")
    cache = json.load(open(a.checkpoint)) if os.path.exists(a.checkpoint) else {}
    corr = carica_correzioni(a.correzioni)
    print(f"Correzioni manuali caricate: {len(corr)}")
    siti = {c: (corr[c] if c in corr else s)
            for c, s in zip(df["CODICESCUOLA"], df["SITOWEBSCUOLA"])}
    origine = {c: ("corretto a mano" if c in corr else "MIM") for c in siti}
    # Le correzioni nuove sostituiscono eventuali risultati già in cache
    for c in corr:
        cache.pop(c, None)
    da_fare = {c: s for c, s in siti.items() if c not in cache}
    print(f"Da elaborare: {len(da_fare)} (già fatte: {len(cache)})")

    with ThreadPoolExecutor(max_workers=a.workers) as ex:
        futuri = {ex.submit(scarica_e_cerca, s): c for c, s in da_fare.items()}
        for i, f in enumerate(as_completed(futuri), 1):
            cache[futuri[f]] = f.result()
            if i % 500 == 0:
                json.dump(cache, open(a.checkpoint, "w"))
                print(i, "fatte")
                time.sleep(0.5)
    json.dump(cache, open(a.checkpoint, "w"))

    df["Sito usato"] = df["CODICESCUOLA"].map(
        lambda c: normalizza_url(siti.get(c, "")) or "")
    df["Origine sito"] = df["CODICESCUOLA"].map(origine).fillna("")
    df["Social"] = df["CODICESCUOLA"].map(cache).fillna("")
    df.to_excel(a.output, index=False, sheet_name="Tutte le scuole")
    print("Salvato", a.output)


if __name__ == "__main__":
    main()
