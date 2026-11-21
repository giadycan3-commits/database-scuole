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
import random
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
        pu = urlparse(href)
        if not pu.path.strip("/") and "id=" not in pu.query:
            continue  # link alla sola home del social, non a un profilo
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
    # link incollato in formato markdown: [testo](https://sito)
    m = re.search(r"\]\((https?://[^)\s]+)\)", s)
    if m:
        s = m.group(1)
    s = s.replace("[", "").replace("]", "").replace(" ", "")
    s = re.sub(r"\.{2,}", ".", s)
    # "https//sito" e "http//sito" senza i due punti
    s = re.sub(r"^(https?)//+", r"\1://", s, flags=re.I)
    s = re.sub(r"^ht+ps?:?/+", "https://", s, flags=re.I)  # "htpp/", "htttp://" ...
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


def varianti_url(url):
    """L'indirizzo del MIM e, se possibile, la variante .edu.it (molte scuole sono passate da .gov.it / .it a .edu.it)."""
    out = [url]
    host = (urlparse(url).netloc or "").lower()
    if host.endswith(".edu.it") or not host.endswith(".it"):
        return out
    base = host[:-len(".gov.it")] if host.endswith(".gov.it") else host[:-len(".it")]
    for h in (base + ".edu.it",):
        v = f"https://{h}/"
        if v not in out:
            out.append(v)
    return out


def risolvi_sito(url, codice_istituto):
    """Prova l'indirizzo e le sue varianti. Restituisce un dict con sito usato, social, origine e verifica."""
    primo_errore = None
    for n, u in enumerate(varianti_url(url)):
        try:
            r = requests.get(u, headers=HEADERS, timeout=15, allow_redirects=True)
            if r.status_code in (429, 503, 509):  # limite di banda / sovraccarico: un nuovo tentativo
                time.sleep(8)
                r = requests.get(u, headers=HEADERS, timeout=15, allow_redirects=True)
        except requests.exceptions.ConnectTimeout:
            esito = "ERRORE: timeout di connessione"
        except requests.exceptions.ReadTimeout:
            esito = "ERRORE: timeout di lettura"
        except requests.exceptions.SSLError as e:
            esito = f"ERRORE SSL: {str(e)[:150]}"
        except requests.exceptions.ConnectionError as e:
            esito = f"ERRORE CONNESSIONE: {str(e)[:200]}"
        except Exception as e:  # anche errori di libreria (indirizzi malformati)
            esito = f"ERRORE: {type(e).__name__}: {str(e)[:150]}"
        else:
            if r.status_code != 200:
                esito = f"ERRORE HTTP {r.status_code}"
            else:
                trovato = codice_istituto.upper() in r.text.upper()
                return {
                    "sito": r.url,
                    "social": " | ".join(estrai_social(r.text, r.url)),
                    "variante": n > 0,
                    "verifica": "codice istituto trovato" if trovato else "codice istituto NON trovato nella home",
                }
        primo_errore = primo_errore or esito
    return {"sito": url, "social": primo_errore, "variante": False, "verifica": ""}


def sito_per_istituto(df, corr):
    """Un sito per ogni istituto di riferimento: correzione manuale > sito della sede > sito più frequente tra i plessi."""
    inst = {c: (i or c) for c, i in zip(df["CODICESCUOLA"], df["CODICEISTITUTORIFERIMENTO"])}
    gruppi = {}
    for c, i in inst.items():
        gruppi.setdefault(i, []).append(c)
    sito_riga = dict(zip(df["CODICESCUOLA"], df["SITOWEBSCUOLA"]))
    risultato = {}
    for i, membri in gruppi.items():
        if i in corr:
            risultato[i] = (corr[i], "corretto a mano")
        elif any(m in corr for m in membri):
            risultato[i] = (corr[next(m for m in membri if m in corr)], "corretto a mano")
        else:
            propri = normalizza_url(sito_riga.get(i, ""))
            if propri:
                risultato[i] = (propri, "MIM")
            else:
                from collections import Counter
                altri = Counter(u for u in (normalizza_url(sito_riga.get(m, "")) for m in membri) if u)
                risultato[i] = (altri.most_common(1)[0][0], "MIM (da un plesso)") if altri else ("", "MIM")
    return inst, risultato


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--input", required=True, help="xlsx con il foglio 'Tutte le scuole'")
    p.add_argument("--output", default="scuole_statali_social.xlsx")
    p.add_argument("--checkpoint", default="social_checkpoint.json")
    p.add_argument("--workers", type=int, default=16)
    p.add_argument("--correzioni", default="data/correzioni_siti.csv",
                   help="CSV con CODICESCUOLA;URL_CORRETTO che sostituisce il sito del MIM")
    p.add_argument("--riprova-errori", action="store_true",
                   help="Rifa solo gli istituti il cui risultato nel checkpoint \u00e8 un errore")
    p.add_argument("--pausa", type=float, default=0.0,
                   help="Pausa casuale (fino a N secondi) prima di ogni richiesta, per non farsi bloccare")
    p.add_argument("--limit", type=int, default=0,
                   help="Elabora solo le prime N scuole (0 = tutte). Utile per il test.")
    a = p.parse_args()
    for percorso in (a.output, a.checkpoint):
        os.makedirs(os.path.dirname(os.path.abspath(percorso)), exist_ok=True)

    df = pd.read_excel(a.input, sheet_name="Tutte le scuole", dtype=str).fillna("")
    if a.limit:
        df = df.head(a.limit).copy()
        print(f"Modalità test: prime {len(df)} scuole")
    corr = carica_correzioni(a.correzioni)
    print(f"Correzioni manuali caricate: {len(corr)}")
    inst, siti = sito_per_istituto(df, corr)

    cache = json.load(open(a.checkpoint)) if os.path.exists(a.checkpoint) else {}
    # i risultati vecchi (testo semplice) o per siti poi corretti non sono più validi
    cache = {i: v for i, v in cache.items() if isinstance(v, dict) and v.get("input") == siti.get(i, ("",))[0]}
    if a.riprova_errori:
        errori = [i for i, v in cache.items() if str(v.get("social", "")).startswith("ERRORE")]
        for i in errori:
            del cache[i]
        print(f"Riprovo {len(errori)} istituti che avevano dato errore")
    da_fare = {i: s for i, s in siti.items() if i not in cache and s[0]}
    ordine = list(da_fare)
    random.shuffle(ordine)  # distribuisce le richieste su host diversi
    da_fare = {i: da_fare[i] for i in ordine}
    print(f"Istituti da elaborare: {len(da_fare)} su {len(siti)} (già fatti: {len(cache)})")

    with ThreadPoolExecutor(max_workers=a.workers) as ex:
        def lavora(url, codice):
            if a.pausa:
                time.sleep(random.uniform(0, a.pausa))
            return risolvi_sito(url, codice)
        futuri = {ex.submit(lavora, s[0], i): i for i, s in da_fare.items()}
        for n, f in enumerate(as_completed(futuri), 1):
            i = futuri[f]
            try:
                risultato = f.result()
            except Exception as e:
                risultato = {"sito": siti[i][0], "social": f"ERRORE: {type(e).__name__}: {str(e)[:150]}",
                             "variante": False, "verifica": ""}
            cache[i] = dict(risultato, input=siti[i][0])
            if n % 500 == 0:
                json.dump(cache, open(a.checkpoint, "w"))
                print(n, "fatti")
                time.sleep(0.5)
    json.dump(cache, open(a.checkpoint, "w"))

    def campo(c, chiave, default=""):
        return cache.get(inst[c], {}).get(chiave, default)

    def origine(c):
        o = siti[inst[c]][1]
        if cache.get(inst[c], {}).get("variante"):
            o += " + variante .edu.it"
        return o

    df["Istituto di riferimento"] = df["CODICESCUOLA"].map(lambda c: inst[c])
    df["Sito usato"] = df["CODICESCUOLA"].map(lambda c: campo(c, "sito") or siti[inst[c]][0])
    df["Origine sito"] = df["CODICESCUOLA"].map(origine)
    df["Verifica sito"] = df["CODICESCUOLA"].map(lambda c: campo(c, "verifica"))
    df["Social"] = df["CODICESCUOLA"].map(lambda c: campo(c, "social"))
    df.to_excel(a.output, index=False, sheet_name="Tutte le scuole")
    print("Salvato", a.output)


if __name__ == "__main__":
    main()
