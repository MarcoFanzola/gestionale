"""Ricevute di pagamento delle polizze (es. Generali): danno un nome preciso al premio pagato.

Dal PDF della ricevuta si leggono data, importo, tipo di premio, prodotto e numero di contratto. Il pagamento
corrispondente (stesso importo, pochi giorni dopo) riceve la categoria giusta e una nota "Prodotto: …", che la
sezione 💎 Investimenti e assicurazioni usa per mostrare per quale polizza hai pagato.
"""
from __future__ import annotations

import re
from datetime import date, timedelta

import database as db
from modules import _pat_regole as regole

_IMPORTO = r"(\d{1,3}(?:\.\d{3})*,\d{2})"


def _num(x: str) -> float:
    return float(x.replace(".", "").replace(",", "."))


def _data(x: str) -> date:
    g, m, a = x.split("/")
    return date(int(a), int(m), int(g))


def leggi_pdf(file) -> dict:
    import pypdf

    testo = "\n".join(p.extract_text() or "" for p in pypdf.PdfReader(file).pages)
    t = re.sub(r"\s+", " ", testo)
    numero = re.search(r"Ricevuta nr\. ?(\S+)", t)
    giorno = re.search(r"Data, ?(\d{2}/\d{2}/\d{4})", t)
    totale = re.search(r"per l.importo di Euro " + _IMPORTO, t)
    if not (giorno and totale):
        raise ValueError("Non sembra una ricevuta di pagamento di una polizza (mancano data o importo).")
    compagnia = "Generali" if "generali" in t.lower() else ""
    voci = []
    corpo = t[totale.end():t.find(" Totale ", totale.end())]
    for m in re.finditer(r"(PREMIO \w+)\s+(.*?)\s*\b(\d{7,10})\b\s+(\d{2}/\d{2}/\d{4})(?:\s+\d{2}/\d{2}/\d{4})?\s+"
                         + _IMPORTO + r"\s*€", corpo):
        prodotto = re.sub(r"^(Prodotto|Numero|contratto|Scadenza|rata|Copertura|Importo)\b\s*", "", m.group(2)).strip()
        voci.append({"tipo_premio": m.group(1).title(), "prodotto": prodotto, "contratto": m.group(3),
                     "scadenza": _data(m.group(4)), "importo": _num(m.group(5))})
    return {"numero": numero.group(1).split("/")[0] if numero else "", "data": _data(giorno.group(1)),
            "totale": _num(totale.group(1)), "compagnia": compagnia, "voci": voci}


def _nome_da_patrimonio(contratto: str) -> str | None:
    """Nome del prodotto già noto dal patrimonio (es. 'GenerAzione Previdente (PIP n. 82143042)')."""
    r = db.leggi("SELECT dettaglio FROM pat_valori WHERE dettaglio LIKE ? ORDER BY data DESC LIMIT 1",
                 (f"%{contratto}%",))
    if not r:
        return None
    return r[0]["dettaglio"].split(" · ")[0].strip()


def descrivi(ric: dict) -> tuple[str, str]:
    """(nota da scrivere sul movimento, categoria)."""
    parti, vita = [], False
    for v in ric["voci"]:
        nome = v["prodotto"] or _nome_da_patrimonio(v["contratto"]) or "polizza"
        if v["contratto"] not in nome:
            nome = f"{nome} n. {v['contratto']}"
        parti.append(nome)
        vita = vita or "VITA" in v["tipo_premio"].upper()
    prodotto = " + ".join(parti) or "polizza"
    if ric["compagnia"] and ric["compagnia"].lower() not in prodotto.lower():
        prodotto = f"{ric['compagnia']} {prodotto}"
    nota = f"Prodotto: {prodotto} · ricevuta {ric['numero']} del {ric['data']:%d/%m/%Y}".replace("  ", " ")
    categoria = regole.CAT_POLIZZE_VITA if vita else regole.CAT_PROTEZIONE
    return nota, categoria


def cerca_pagamento(ric: dict) -> dict | None:
    """Pagamento con lo stesso importo, tra 3 giorni prima e 10 giorni dopo la ricevuta."""
    da = (ric["data"] - timedelta(days=3)).isoformat()
    a = (ric["data"] + timedelta(days=10)).isoformat()
    righe = db.leggi("""SELECT m.id, m.data, m.descrizione, m.importo, m.note, c.nome AS categoria
                        FROM pat_movimenti m JOIN pat_categorie c ON c.id = m.categoria_id
                        WHERE c.tipo IN ('Assicurazione', 'Investimento', 'Spesa corrente')
                          AND abs(m.importo - ?) < 0.01 AND m.data BETWEEN ? AND ?
                        ORDER BY abs(julianday(m.data) - julianday(?))""",
                     (ric["totale"], da, a, ric["data"].isoformat()))
    return righe[0] if righe else None
