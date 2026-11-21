#!/usr/bin/env python3
"""
Database Excel delle sole scuole statali (pubbliche) italiane, a partire
dal CSV di anagrafe del MIM (SCUANAGRAFESTAT...).

Uso:
  python3 costruisci_database_pubbliche.py --statali FILE.csv --out scuole_statali.xlsx

Fogli: Riepilogo, Tutte le scuole, Infanzia, Primaria, Secondaria I grado,
Secondaria II - Licei, Secondaria II - Tecnici, Secondaria II - Professionali,
Secondaria II - Altro.
"""
import argparse
import csv

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

COL_TIPO_GRADO = "DESCRIZIONETIPOLOGIAGRADOISTRUZIONESCUOLA"
COL_CARATTERISTICA = "DESCRIZIONECARATTERISTICASCUOLA"
COL_DENOMINAZIONE = "DENOMINAZIONESCUOLA"
COL_CODICE = "CODICESCUOLA"

HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF")


def leggi_csv(percorso):
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            return pd.read_csv(percorso, sep=",", dtype=str, encoding=enc,
                               quoting=csv.QUOTE_MINIMAL, keep_default_na=False)
        except UnicodeDecodeError:
            continue
        except pd.errors.ParserError:
            return pd.read_csv(percorso, sep=";", dtype=str, encoding=enc,
                               keep_default_na=False)
    raise SystemExit(f"Impossibile leggere {percorso}")


SECONDARIA_II_PREFISSI = ("LICEO", "ISTITUTO TECNIC", "IST TEC", "IST PROF", "ISTITUTO PROF",
                          "ISTITUTO MAGISTRALE", "SCUOLA MAGISTRALE", "ISTITUTO D'ARTE",
                          "ISTITUTO SUPERIORE")


def classifica_grado(tipo):
    """La colonna TIPOLOGIA del MIM contiene direttamente il tipo di scuola."""
    t = (tipo or "").upper().strip()
    if t == "SCUOLA INFANZIA":
        return "Infanzia"
    if t == "SCUOLA PRIMARIA":
        return "Primaria"
    if t == "SCUOLA PRIMO GRADO":
        return "Secondaria I grado"
    if t == "ISTITUTO COMPRENSIVO":
        return "Istituto comprensivo"
    if t.startswith(SECONDARIA_II_PREFISSI):
        return "Secondaria II"
    return "Altro"


def classifica_indirizzo(tipo):
    t = (tipo or "").upper().strip()
    if t.startswith("LICEO"):
        return "Licei"
    if t.startswith(("ISTITUTO TECNIC", "IST TEC")):
        return "Tecnici"
    if t.startswith(("IST PROF", "ISTITUTO PROF")):
        return "Professionali"
    if t == "ISTITUTO SUPERIORE":
        return "Istituto superiore (indirizzo non indicato)"
    return "Altro indirizzo"


def scrivi_foglio(wb, nome, df):
    ws = wb.create_sheet(title=nome[:31])
    if df.empty:
        ws.append(["Nessuna scuola in questa categoria"])
        return
    ws.append(list(df.columns))
    for cell in ws[1]:
        cell.fill, cell.font = HEADER_FILL, HEADER_FONT
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    for riga in df.itertuples(index=False):
        ws.append(list(riga))
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for i, col in enumerate(df.columns, start=1):
        lung = max([len(str(col))] + [len(str(v)) for v in df[col].head(500)])
        ws.column_dimensions[get_column_letter(i)].width = min(max(10, lung + 2), 60)


def main():
    p = argparse.ArgumentParser()
    p.add_argument("--statali", required=True)
    p.add_argument("--out", default="scuole_statali.xlsx")
    a = p.parse_args()

    df = leggi_csv(a.statali)
    df["Ordine di scuola"] = df[COL_TIPO_GRADO].map(classifica_grado)
    df["Indirizzo II grado"] = ""
    sup = df["Ordine di scuola"] == "Secondaria II"
    df.loc[sup, "Indirizzo II grado"] = df.loc[sup, COL_TIPO_GRADO].map(classifica_indirizzo)

    prime = ["Ordine di scuola", "Indirizzo II grado", COL_CODICE, COL_DENOMINAZIONE,
             "REGIONE", "PROVINCIA", "DESCRIZIONECOMUNE", "INDIRIZZOSCUOLA",
             COL_CARATTERISTICA, COL_TIPO_GRADO]
    prime = [c for c in prime if c in df.columns]
    df = df[prime + [c for c in df.columns if c not in prime]]

    wb = Workbook()
    wb.remove(wb.active)

    # Riepilogo con formule: si aggiorna se si modificano i dati
    ws = wb.create_sheet("Riepilogo")
    ws.append(["Ordine di scuola", "Scuole statali"])
    for cell in ws[1]:
        cell.fill, cell.font = HEADER_FILL, HEADER_FONT
    ultima = len(df) + 1
    ordini = ["Infanzia", "Primaria", "Secondaria I grado", "Istituto comprensivo",
              "Secondaria II", "Altro"]
    for i, o in enumerate(ordini, start=2):
        ws.append([o, f"=COUNTIF('Tutte le scuole'!$A$2:$A${ultima},A{i})"])
    ws.append(["Totale", f"=SUM(B2:B{len(ordini)+1})"])
    for cell in ws[len(ordini) + 2]:
        cell.font = Font(bold=True)
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 18

    scrivi_foglio(wb, "Tutte le scuole", df)
    for o in ["Infanzia", "Primaria", "Secondaria I grado", "Istituto comprensivo"]:
        scrivi_foglio(wb, o, df[df["Ordine di scuola"] == o])

    sec2 = df[df["Ordine di scuola"] == "Secondaria II"]
    for ind in ["Licei", "Tecnici", "Professionali", "Istituto superiore (indirizzo non indicato)",
                "Altro indirizzo"]:
        nome = "Secondaria II - " + ("Non indicato" if "non indicato" in ind else ind)
        scrivi_foglio(wb, nome, sec2[sec2["Indirizzo II grado"] == ind])
    scrivi_foglio(wb, "Altro", df[df["Ordine di scuola"] == "Altro"])

    wb.save(a.out)
    print(f"Creato {a.out}: {len(df)} scuole statali")
    print(df["Ordine di scuola"].value_counts().to_string())
    print(sec2["Indirizzo II grado"].value_counts().to_string())


if __name__ == "__main__":
    main()
