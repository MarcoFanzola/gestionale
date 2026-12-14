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
    righe = []
    for _, r in entrate.iterrows():
        desc, cat = _entrata(_pulisci(r["Descrizione"]), _pulisci(r.get("Descrizione_Completa")))
        # sconti, abbuoni, rimborsi del fondo sanitario: riducono il relativo costo invece di essere entrate
        cat = regole.categoria_rettifica(desc, entrata=True) or cat
        righe.append({"data": pd.to_datetime(r["Data_Operazione"]).date(), "descrizione": desc.upper()[:90],
                      "importo": round(float(r["Entrate"]), 2), "metodo": "Conto Fineco", "categoria": cat,
                      "note": "", "verso": "entrata"})
    info = {"banca": "Fineco", "uscite_ignorate": int((pd.to_numeric(df["Uscite"], errors="coerce").fillna(0) != 0).sum())}
    return pd.DataFrame(righe, columns=["data", "descrizione", "importo", "metodo", "categoria", "note", "verso"]), info
