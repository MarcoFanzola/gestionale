"""Rimborsi FASI (Fondo Assistenza Sanitaria Integrativa): il rimborso riduce la spesa sanitaria.

Dal "prospetto di liquidazione" (PDF) si leggono pratica, importo liquidato e fatture rimborsate. Il bonifico
del FASI viene registrato come importo NEGATIVO nella categoria "Salute e benessere" (così la spesa sanitaria
risulta al netto del rimborso) e ogni fattura viene collegata, se la trovo, alla spesa che avevi registrato.
Tutto resta tracciato nella tabella pat_fasi.
"""
from __future__ import annotations

import re
from datetime import date, timedelta

import pandas as pd

import database as db

CATEGORIA = "Salute e benessere"

SCHEMA = """
CREATE TABLE IF NOT EXISTS pat_fasi (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    pratica         TEXT NOT NULL,          -- es. 3/2026
    data_valuta     TEXT,
    fattura         TEXT NOT NULL,
    data_fattura    TEXT,
    richiesto       REAL,
    non_rimborsabile REAL,
    liquidato       REAL,
    spesa_id        INTEGER,                -- spesa registrata a cui si riferisce la fattura
    rimborso_id     INTEGER,                -- movimento del bonifico FASI (importo negativo)
    creato          TEXT DEFAULT (datetime('now','localtime')),
    UNIQUE (pratica, fattura)
);
"""


def init_db(conn):
    conn.executescript(SCHEMA)


def _num(x: str) -> float:
    return float(x.replace(".", "").replace(",", "."))


def _it(x: float) -> str:
    return f"{x:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _data(x: str) -> date:
    g, m, a = x.split("/")
    return date(int(a), int(m), int(g))


def leggi_pdf(file) -> dict:
    import pypdf

    testo = "\n".join(p.extract_text() or "" for p in pypdf.PdfReader(file).pages)
    if "FASI" not in testo.upper() and "fasi.it" not in testo:
        raise ValueError("Non sembra un prospetto di liquidazione FASI.")
    t = re.sub(r"[ \t]+", " ", testo)
    pratica = re.search(r"Richiesta di prestazioni (\d+)/(\d{4})/\d+", t)
    importo = re.search(r"l'importo di Euro ([\d.]+,\d{2})", t)
    valuta = re.search(r"valuta fissa (\d{2}/\d{2}/\d{4})", t)
    if not (pratica and importo):
        raise ValueError("Nel prospetto non trovo il numero di pratica o l'importo liquidato.")
    fatture = []
    for m in re.finditer(r"Fattura n\. ?(\S+) del (\d{2}/\d{2}/\d{4}).*?Totale ([\d.]+,\d{2}) ([\d.]+,\d{2}) "
                         r"([\d.]+,\d{2}) ([\d.]+,\d{2}) ([\d.]+,\d{2}) ([\d.]+,\d{2})", t, re.S):
        fatture.append({"fattura": m[1], "data_fattura": _data(m[2]), "richiesto": _num(m[3]),
                        "non_rimborsabile": _num(m[5]), "liquidato": _num(m[8])})
    return {"pratica": f"{pratica[1]}/{pratica[2]}", "numero": pratica[1], "anno": pratica[2],
            "liquidato": _num(importo[1]), "data_valuta": _data(valuta[1]) if valuta else None,
            "fatture": fatture}


def _cerca_rimborso(p: dict) -> dict | None:
    """Bonifico del FASI già registrato (es. dall'export Fineco), riconosciuto dal riferimento della pratica
    ('RIF 2026/3/…') oppure da importo e data."""
    righe = db.leggi("""SELECT m.id, m.data, m.descrizione, m.importo, c.nome AS categoria FROM pat_movimenti m
                        JOIN pat_categorie c ON c.id=m.categoria_id
                        WHERE (upper(m.descrizione) LIKE '%FASI%' OR upper(m.descrizione) LIKE '%ASSISTENZA SANITARIA%')
                        ORDER BY m.data DESC""")
    rif = re.compile(rf"RIF\s*{p['anno']}/{p['numero']}/")
    for r in righe:
        if rif.search(r["descrizione"].upper()):
            return r
    if p["data_valuta"]:
        for r in righe:
            if abs(abs(r["importo"]) - p["liquidato"]) < 0.01 and \
                    abs((date.fromisoformat(r["data"]) - p["data_valuta"]).days) <= 10:
                return r
    return None


def _cerca_spesa(f: dict, usate: set) -> dict | None:
    """Spesa registrata per la fattura, pagata tra 15 giorni prima e 90 giorni dopo la data della fattura.
    Prima cerco l'importo esatto (meglio se in Salute, data più vicina); se non c'è, accetto una spesa di
    Salute con importo simile (differenza fino a 2 € o al 3%: es. fattura 106,10 pagata 107,00)."""
    da = (f["data_fattura"] - timedelta(days=15)).isoformat()
    a = (f["data_fattura"] + timedelta(days=90)).isoformat()
    tolleranza = max(2.0, f["richiesto"] * 0.03)
    righe = db.leggi("""SELECT m.id, m.data, m.descrizione, m.importo, c.nome AS categoria FROM pat_movimenti m
                        JOIN pat_categorie c ON c.id=m.categoria_id
                        WHERE c.tipo='Spesa corrente' AND abs(m.importo - ?) <= ? AND m.data BETWEEN ? AND ?""",
                     (f["richiesto"], tolleranza, da, a))
    righe = [r for r in righe if r["id"] not in usate]

    def giorni(r):
        return abs((date.fromisoformat(r["data"]) - f["data_fattura"]).days)

    esatte = [r for r in righe if abs(r["importo"] - f["richiesto"]) < 0.01]
    if esatte:
        return min(esatte, key=lambda r: (r["categoria"] != CATEGORIA, giorni(r)))
    simili = [r for r in righe if r["categoria"] == CATEGORIA]
    if simili:
        return min(simili, key=lambda r: (giorni(r), abs(r["importo"] - f["richiesto"])))
    return None


def anteprima(pratiche: list[dict]) -> tuple[pd.DataFrame, list[dict]]:
    """Tabella da mostrare prima di applicare e piano delle modifiche."""
    righe, piano, usate = [], [], set()
    for p in pratiche:
        rimborso = _cerca_rimborso(p)
        voci = []
        for f in p["fatture"]:
            spesa = _cerca_spesa(f, usate)
            if spesa:
                usate.add(spesa["id"])
            voci.append((f, spesa))
            righe.append({"Pratica": p["pratica"], "Fattura": f"{f['fattura']} del {f['data_fattura']:%d/%m/%Y}",
                          "Pagato": f["richiesto"], "Rimborsato": f["liquidato"],
                          "Costo netto": round(f["richiesto"] - f["liquidato"], 2),
                          "Spesa collegata": (f"{date.fromisoformat(spesa['data']):%d/%m/%Y} {spesa['descrizione']}"
                                              + ("" if abs(spesa["importo"] - f["richiesto"]) < 0.01 else
                                                 f" (pagati {_it(spesa['importo'])} €)")
                                              if spesa else "— non trovata (il rimborso riduce comunque la "
                                                            "categoria Salute)")})
        piano.append({"pratica": p, "rimborso": rimborso, "voci": voci})
    return pd.DataFrame(righe), piano


def applica(piano: list[dict], metodo_id: int | None, categoria_id: int) -> tuple[int, int]:
    """Registra/converte i rimborsi e collega le fatture. Ritorna (pratiche, fatture collegate)."""
    collegate = 0
    with db.connessione() as conn:
        for voce in piano:
            p, rimborso = voce["pratica"], voce["rimborso"]
            dettaglio = "; ".join(f"fattura {f['fattura']} del {f['data_fattura']:%d/%m}: pagati {_it(f['richiesto'])}, "
                                  f"rimborsati {_it(f['liquidato'])}" for f, _ in voce["voci"])
            nota = f"Rimborso FASI pratica {p['pratica']} — {dettaglio}"
            if rimborso:
                conn.execute("UPDATE pat_movimenti SET categoria_id=?, importo=?, note=? WHERE id=?",
                             (categoria_id, -p["liquidato"], nota, rimborso["id"]))
                rid = rimborso["id"]
            else:
                cur = conn.execute("""INSERT INTO pat_movimenti (data, descrizione, importo, categoria_id, metodo_id,
                                      note, origine) VALUES (?,?,?,?,?,?, 'FASI')""",
                                   ((p["data_valuta"] or date.today()).isoformat(),
                                    f"FASI - RIMBORSO PRATICA {p['pratica']}", -p["liquidato"], categoria_id,
                                    metodo_id, nota))
                rid = cur.lastrowid
            for f, spesa in voce["voci"]:
                if spesa:
                    collegate += 1
                    nota_spesa = (f"Rimborsata dal FASI per {_it(f['liquidato'])} € (pratica {p['pratica']}): "
                                  f"costo netto {_it(spesa['importo'] - f['liquidato'])} €")
                    conn.execute("UPDATE pat_movimenti SET note = CASE WHEN note IS NULL OR note='' THEN ? "
                                 "WHEN instr(note, ?) > 0 THEN note ELSE note || ' · ' || ? END WHERE id=?",
                                 (nota_spesa, f"pratica {p['pratica']}", nota_spesa, spesa["id"]))
                conn.execute("""INSERT OR REPLACE INTO pat_fasi (pratica, data_valuta, fattura, data_fattura, richiesto,
                                non_rimborsabile, liquidato, spesa_id, rimborso_id) VALUES (?,?,?,?,?,?,?,?,?)""",
                             (p["pratica"], p["data_valuta"].isoformat() if p["data_valuta"] else None, f["fattura"],
                              f["data_fattura"].isoformat(), f["richiesto"], f["non_rimborsabile"], f["liquidato"],
                              spesa["id"] if spesa else None, rid))
                if spesa:   # il rimborso riduce proprio questa spesa (e conta nel suo mese)
                    conn.execute("""INSERT INTO pat_rimborsi (rimborso_id, spesa_id, importo, origine)
                                    VALUES (?,?,?, 'FASI') ON CONFLICT (rimborso_id, spesa_id)
                                    DO UPDATE SET importo = excluded.importo""",
                                 (rid, spesa["id"], f["liquidato"]))
    return len(piano), collegate


def storico() -> pd.DataFrame:
    return db.leggi_df("""SELECT pratica AS Pratica, data_valuta AS Accredito, fattura AS Fattura,
                                 data_fattura AS "Data fattura", richiesto AS Pagato, liquidato AS Rimborsato,
                                 richiesto - liquidato AS "Costo netto",
                                 CASE WHEN spesa_id IS NULL THEN 'no' ELSE 'sì' END AS "Spesa collegata"
                          FROM pat_fasi ORDER BY data_valuta DESC, data_fattura""")
