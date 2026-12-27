"""Lettura dei movimenti esportati dalle banche (per ora: conto corrente Fineco, .xlsx).

Ogni lettore ritorna un DataFrame con le colonne usate dall'importazione:
data, descrizione, importo (positivo), metodo (= conto), categoria, note
"""
from __future__ import annotations

import re

import pandas as pd

from modules import _pat_regole as regole

TITOLARE = ("FANZOLA", "MARCO")   # bonifici in cui l'ordinante è il titolare = giroconti tra conti propri


def _pulisci(testo) -> str:
    return re.sub(r"\s+", " ", str(testo or "")).strip()


def _ordinante(completa: str) -> str:
    m = re.search(r"Ord(?:inante)?\s*:\s*(.+?)\s+Ben(?:eficiario)?\s*:", completa, re.I)
    return _pulisci(m[1]) if m else ""


def _causale(completa: str) -> str:
    m = re.search(r"(?:Info-Cli|Causale)\s*:\s*(.+)$", completa, re.I)
    return _pulisci(m[1])[:60] if m else ""


def _e_titolare(nome: str) -> bool:
    compatto = nome.upper().replace(" ", "")
    return all(p in compatto for p in TITOLARE)


def _testo(tipo_op: str, completa: str) -> str:
    """'TIPO - dettaglio' senza ripetere il tipo se il dettaglio lo contiene già."""
    c = _pulisci(completa)
    if c.lower().startswith(tipo_op.lower()) or tipo_op.lower() in c.lower()[:40]:
        return c[:70]
    return f"{tipo_op} - {c[:55]}".rstrip(" -")


def _entrata(tipo_op: str, completa: str) -> tuple[str, str]:
    """(descrizione, categoria) di un'entrata Fineco."""
    t = tipo_op.lower()
    ordin = _ordinante(completa)
    if t.startswith("stipendio"):
        return f"{ordin or 'STIPENDIO'} - STIPENDIO", "Stipendio"
    if t.startswith("compravendita titoli"):
        from modules._pat_controllo import titolo_fineco
        return f"VENDITA TITOLI - {titolo_fineco(completa)}", "Disinvestimenti"
    if any(t.startswith(k) for k in ("rimborso fondi", "vendita fondi", "riscatto", "rimborso quote")):
        from modules._pat_controllo import titolo_fineco
        return f"RIMBORSO FONDO - {titolo_fineco(completa)}", "Disinvestimenti"
    if t.startswith("multifunzione") or t.startswith("carta di credito"):
        return f"STORNO CARTA - {_pulisci(completa).upper()[:50]}", "Rimborsi"
    if regole.e_disinvestimento(f"{tipo_op} {completa}"):
        return _testo(tipo_op, completa), "Disinvestimenti"
    if any(k in t for k in ("dividendo", "div.lordo", "cedol", "proventi", "interessi")):
        dettaglio = re.sub(r"^(Div\.su|Div\.lordo su)\s*", "", _pulisci(completa), flags=re.I)[:50]
        return f"{tipo_op.upper()} - {dettaglio}", "Rendite finanziarie"
    if t.startswith("rimborso titoli") or t.startswith("vendita"):
        return _testo(tipo_op, completa), "Disinvestimenti"
    if t.startswith("bonifico") or t.startswith("giroconto"):
        if ordin and _e_titolare(ordin):
            return f"GIROCONTO DA ALTRO CONTO - {_causale(completa)}".rstrip(" -"), "Giroconto"
        causale = _causale(completa)
        return (f"{ordin or 'BONIFICO RICEVUTO'}" + (f" - {causale}" if causale else "")), "Rimborsi"
    if any(k in t for k in ("storno", "sconto", "abbuono", "rimborso")):
        return _testo(tipo_op, completa), "Rimborsi"
    return _testo(tipo_op, completa), "Altre entrate"


def e_fineco_movimenti(file) -> bool:
    try:
        file.seek(0)
        testa = pd.read_excel(file, header=None, nrows=15)
        file.seek(0)
    except Exception:
        return False
    celle = [str(c).strip() for c in testa.values.ravel()]
    return any(c.startswith("Conto Corrente:") for c in celle) and any(c == "Data_Operazione" for c in celle)


def leggi_fineco_movimenti(file) -> tuple[pd.DataFrame, dict]:
    """Movimenti del conto corrente Fineco. Per ora importa le ENTRATE; le uscite servono al
    controllo incrociato con le spese (in preparazione) e vengono solo contate."""
    file.seek(0)
    grezzo = pd.read_excel(file, header=None)
    riga = grezzo.index[grezzo[0].astype(str).str.strip() == "Data_Operazione"][0]
    file.seek(0)
    df = pd.read_excel(file, header=riga)
    df = df[pd.to_datetime(df["Data_Operazione"], errors="coerce").notna()]
    if "Stato" in df.columns:
        df = df[~df["Stato"].astype(str).str.contains("annull", case=False)]
    entrate = df[pd.to_numeric(df["Entrate"], errors="coerce").fillna(0) > 0]
    # storno di un acquisto con la carta presente nello stesso file: si annulla con l'addebito (nel controllo
    # estratti), quindi non è un rimborso da importare
    carta = df[df["Descrizione"].astype(str).str.upper().str.startswith("MULTIFUNZIONE")]
    addebiti = [(pd.to_datetime(r["Data_Operazione"]), round(-float(r["Uscite"]), 2)) for _, r in carta.iterrows()
                if pd.notna(pd.to_numeric(r["Uscite"], errors="coerce"))]

    def _storno_annullato(r) -> bool:
        if not str(r["Descrizione"]).upper().startswith("MULTIFUNZIONE"):
            return False
        g, imp = pd.to_datetime(r["Data_Operazione"]), round(float(r["Entrate"]), 2)
        return any(abs(a - imp) < 0.01 and abs((g - d).days) <= 40 for d, a in addebiti)

    entrate = entrate[[not _storno_annullato(r) for _, r in entrate.iterrows()]]
    righe = []
    for _, r in entrate.iterrows():
        desc, cat = _entrata(_pulisci(r["Descrizione"]), _pulisci(r.get("Descrizione_Completa")))
        # sconti, abbuoni, rimborsi del fondo sanitario: riducono il relativo costo invece di essere entrate
        cat = regole.categoria_rettifica(desc, entrata=True) or cat
        righe.append({"data": pd.to_datetime(r["Data_Operazione"]).date(), "descrizione": desc.upper()[:90],
                      "importo": round(float(r["Entrate"]), 2), "metodo": "Conto Fineco", "categoria": cat,
                      "note": "", "verso": "entrata"})
    # un ordine venduto in più tranche (stesso giorno, stesso titolo) = un solo disinvestimento, come nel dossier
    if righe:
        tab = pd.DataFrame(righe)
        vend = tab["descrizione"].str.startswith("VENDITA TITOLI - ")
        unite = tab[vend].groupby(["data", "descrizione"], as_index=False, sort=False).agg(
            {"importo": "sum", "metodo": "first", "categoria": "first", "note": "first", "verso": "first"})
        unite["importo"] = unite["importo"].round(2)
        righe = pd.concat([tab[~vend], unite]).sort_values("data", ascending=False).to_dict("records")
    info = {"banca": "Fineco", "uscite_ignorate": int((pd.to_numeric(df["Uscite"], errors="coerce").fillna(0) != 0).sum())}
    return pd.DataFrame(righe, columns=["data", "descrizione", "importo", "metodo", "categoria", "note", "verso"]), info


# --------------------------------------------------------------------------
# Dossier titoli Fineco ("Movimenti Dossier Titoli"): acquisti e vendite di titoli, fondi ed ETF
# --------------------------------------------------------------------------
METODO_DOSSIER = "Dossier titoli Fineco"


def e_fineco_dossier(file) -> bool:
    try:
        file.seek(0)
        testa = pd.read_excel(file, header=None, nrows=8)
        file.seek(0)
    except Exception:
        return False
    celle = " ".join(str(c) for c in testa.values.ravel())
    return "MOVIMENTI TITOLI" in celle.upper() and "Dossier n." in celle


def leggi_fineco_dossier(file) -> tuple[pd.DataFrame, dict]:
    """Acquisti (compravendite, sottoscrizioni di fondi/sicav) = investimenti; vendite e rimborsi di titoli =
    disinvestimenti. Il 'portafoglio remunerato' (prestito titoli: acquisto e vendita uguali nello stesso giorno)
    e i proventi reinvestiti dei fondi non sono movimenti di denaro e vengono ignorati."""
    file.seek(0)
    grezzo = pd.read_excel(file, header=None)
    dossier = re.search(r"Dossier n\.:?\s*(\d+)", str(grezzo.iloc[0, 0]))
    riga = grezzo.index[grezzo[0].astype(str).str.strip() == "Operazione"][0]
    file.seek(0)
    df = pd.read_excel(file, header=riga)
    df = df[pd.to_datetime(df["Operazione"], dayfirst=True, errors="coerce").notna()].copy()
    df["giorno"] = pd.to_datetime(df["Operazione"], dayfirst=True).dt.date
    desc = df["Descrizione"].astype(str).str.lower()
    acquisto = (df["Segno"] == "A") & (desc.str.contains("compravendita") | desc.str.contains("sottoscrizione"))
    vendita = (df["Segno"] == "V") & (desc.str.contains("compravendita") | desc.str.contains("rimborso")
                                      | desc.str.contains("riscatto") | desc.str.contains("vendita"))
    usati = df[acquisto | vendita].copy()
    usati["tipo"] = ["acquisto" if a else "vendita" for a in acquisto[acquisto | vendita]]
    righe = []
    for (giorno, tipo, titolo, isin, operazione), g in usati.groupby(
            ["giorno", "tipo", "Titolo", "Isin", "Descrizione"], sort=False):
        totale = round(float(pd.to_numeric(g["Controvalore"], errors="coerce").sum()), 2)
        quantita = float(pd.to_numeric(g["Quantita"], errors="coerce").sum())
        if "sottoscrizione" in operazione.lower():
            testo = f"SOTTOSCRIZIONE FONDO - {titolo}"
        elif "rimborso" in operazione.lower():
            testo = f"RIMBORSO TITOLI - {titolo}"
        else:
            testo = f"{'ACQUISTO' if tipo == 'acquisto' else 'VENDITA'} TITOLI - {titolo}"
        qt = f"{quantita:,.4f}".rstrip("0").rstrip(".").replace(",", "X").replace(".", ",").replace("X", ".")
        righe.append({"data": giorno, "descrizione": f"{testo.strip()} ({isin})".upper()[:90], "importo": totale,
                      "metodo": METODO_DOSSIER,
                      "categoria": "Investimenti" if tipo == "acquisto" else "Disinvestimenti",
                      "note": f"Dossier {dossier.group(1) if dossier else ''} · quantità {qt}",
                      "verso": "uscita" if tipo == "acquisto" else "entrata"})
    ignorati = len(df) - len(usati)
    info = {"banca": "Fineco · dossier titoli", "dossier": True, "ignorati": ignorati}
    return pd.DataFrame(righe, columns=["data", "descrizione", "importo", "metodo", "categoria", "note", "verso"]), info
