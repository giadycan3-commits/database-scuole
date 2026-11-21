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
from urllib.parse import parse_qs, quote_plus, unquote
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


ESCLUDI_DOMINI = ("istruzione.it", "miur.gov.it", "governo.it", "gov.it/", "regione.", "comune.",
                  "usr.", "indire.it", "invalsi.it", "scuolainchiaro", "cercalatuascuola")
STOP = {"IC", "I.C.", "ISTITUTO", "COMPRENSIVO", "SCUOLA", "DI", "DEL", "DELLA", "DE", "E", "D.D.",
        "CIRCOLO", "SUPERIORE", "STATALE", "LICEO", "I.I.S.", "IIS", "ITI", "IPSIA", "IST."}


def _dominio_scolastico(url):
    host = (urlparse(url).netloc or "").lower()
    if not (host.endswith(".edu.it") or host.endswith(".gov.it")):
        return False
    return not any(x in host for x in ESCLUDI_DOMINI)


def _decodifica_bing(href):
    """I link di Bing possono essere redirect 'bing.com/ck/a?...&u=a1<base64>'."""
    import base64
    if "bing.com/ck/a" in href:
        u = parse_qs(urlparse(href).query).get("u", [""])[0]
        if u.startswith("a1"):
            b = u[2:]
            try:
                return base64.urlsafe_b64decode(b + "=" * (-len(b) % 4)).decode()
            except Exception:
                return ""
    return href


def _raccogli(links):
    out = []
    for href in links:
        if href.startswith("http") and _dominio_scolastico(href):
            radice = "{0.scheme}://{0.netloc}/".format(urlparse(href))
            if radice not in out:
                out.append(radice)
    return out[:4]


def cerca_candidati(denominazione, comune):
    """Cerca prima su Bing poi su DuckDuckGo. Restituisce fino a 4 URL .edu.it/.gov.it,
    oppure None se tutti i motori rifiutano la richiesta."""
    q = quote_plus(f"{denominazione} {comune} sito ufficiale")
    risposto = False
    # Bing
    try:
        r = requests.get(f"https://www.bing.com/search?q={q}&setlang=it&cc=IT", headers=HEADERS, timeout=20)
        if r.status_code == 200 and "b_algo" in r.text:
            risposto = True
            soup = BeautifulSoup(r.text, "html.parser")
            links = [_decodifica_bing(a.get("href", "")) for a in soup.select("li.b_algo h2 a")]
            out = _raccogli(links)
            if out:
                return out
        else:
            print("Bing: stato", r.status_code, "b_algo" in r.text, flush=True)
    except requests.RequestException as e:
        print("Bing: errore", type(e).__name__, flush=True)
    # DuckDuckGo
    try:
        r = requests.get(f"https://html.duckduckgo.com/html/?q={q}", headers=HEADERS, timeout=20)
        if r.status_code == 200 and "result__a" in r.text:
            risposto = True
            soup = BeautifulSoup(r.text, "html.parser")
            links = []
            for a in soup.select("a.result__a"):
                href = a.get("href", "")
                if "uddg=" in href:
                    href = unquote(parse_qs(urlparse(href).query).get("uddg", [""])[0])
                links.append(href)
            return _raccogli(links)
        print("DuckDuckGo: stato", r.status_code, flush=True)
    except requests.RequestException as e:
        print("DuckDuckGo: errore", type(e).__name__, flush=True)
    return [] if risposto else None


def verifica_candidato(url, codice, denominazione, comune):
    """'codice' se nella home compare il codice meccanografico, 'nome' se compaiono comune e nome, altrimenti None."""
    try:
        r = requests.get(url, headers=HEADERS, timeout=15)
        if r.status_code != 200:
            return None, None
    except requests.RequestException:
        return None, None
    testo = r.text.upper()
    if codice.upper() in testo:
        return "codice", r.url
    parole = [w for w in re.findall(r"[A-ZÀ-Ü]{4,}", denominazione.upper()) if w not in STOP]
    if comune.upper() in testo and parole and all(w in testo for w in parole[:2]):
        return "nome", r.url
    return None, None


def trova_sito(codice, denominazione, comune):
    cand = cerca_candidati(denominazione, comune)
    if cand is None:
        return None, "bloccata"
    for url in cand:
        esito, finale = verifica_candidato(url, codice, denominazione, comune)
        if esito:
            return finale, esito
    return "", "nessuno"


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
    p.add_argument("--cerca-sito", action="store_true",
                   help="Per le scuole il cui sito non risponde, cerca il sito con una ricerca web")
    p.add_argument("--pausa", type=float, default=3.0, help="Secondi tra una ricerca e l'altra")
    p.add_argument("--max-ricerche", type=int, default=0, help="Massimo di ricerche (0 = tutte)")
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

    if a.cerca_sito:
        ric_file = a.checkpoint.replace(".json", "_ricerca.json")
        ricerche = json.load(open(ric_file)) if os.path.exists(ric_file) else {}
        info = {r.CODICESCUOLA: (r.DENOMINAZIONESCUOLA, r.DESCRIZIONECOMUNE) for r in df.itertuples()}
        guasti = [c for c in siti if c not in corr and (
            cache.get(c, "").startswith("ERRORE") or not normalizza_url(siti[c]))]
        guasti = [c for c in guasti if c not in ricerche]
        if a.max_ricerche:
            guasti = guasti[:a.max_ricerche]
        print(f"Ricerca del sito per {len(guasti)} scuole")
        for i, c in enumerate(guasti, 1):
            url, esito = trova_sito(c, *info[c])
            if esito == "bloccata":
                print("Ricerca bloccata dal motore: mi fermo e salvo quanto fatto")
                break
            ricerche[c] = [url, esito]
            if url:
                siti[c] = url
                origine[c] = ("trovato da ricerca (codice verificato)" if esito == "codice"
                              else "trovato da ricerca (da verificare)")
                cache[c] = scarica_e_cerca(url)
            if i % 50 == 0:
                json.dump(ricerche, open(ric_file, "w"))
                json.dump(cache, open(a.checkpoint, "w"))
                print(i, "ricerche fatte")
            time.sleep(a.pausa)
        json.dump(ricerche, open(ric_file, "w"))
        json.dump(cache, open(a.checkpoint, "w"))
        # riapplica i siti trovati nelle esecuzioni precedenti
        for c, (url, esito) in ricerche.items():
            if url and c in siti and origine.get(c) == "MIM":
                siti[c] = url
                origine[c] = ("trovato da ricerca (codice verificato)" if esito == "codice"
                              else "trovato da ricerca (da verificare)")

    df["Sito usato"] = df["CODICESCUOLA"].map(
        lambda c: normalizza_url(siti.get(c, "")) or "")
    df["Origine sito"] = df["CODICESCUOLA"].map(origine).fillna("")
    df["Social"] = df["CODICESCUOLA"].map(cache).fillna("")
    df.to_excel(a.output, index=False, sheet_name="Tutte le scuole")
    print("Salvato", a.output)


if __name__ == "__main__":
    main()
