"""Gestione Patrimoniale e Spese: spese ed entrate, riepiloghi (e, nei prossimi passi,
patrimonio per istituto ed estratti conto)."""
from __future__ import annotations

import io
import re
from collections import Counter
from datetime import date, datetime, timedelta

import altair as alt
import pandas as pd
import streamlit as st

import database as db
from modules import _pat_banche as banche
from modules import _pat_controllo as controllo
from modules import _pat_fasi as fasi
from modules import _pat_ricevute as ricevute
from modules import _pat_patrimonio as patrimonio
from modules import _pat_posizioni as posizioni
from modules import _pat_rendimenti as rendimenti
from modules import _pat_regole as regole

MODULE_INFO = {
    "titolo": "Gestione Patrimoniale e Spese",
    "icona": "💼",
    "ordine": 10,
    "categorie_documenti": ["Estratti conto", "Investimenti", "Ricevute e scontrini"],
}

USCITA, ENTRATA = "➖ Uscita", "➕ Entrata"
VALUTE_SPESA = ["EUR", "HUF", "USD", "GBP", "CHF", "CZK", "PLN", "DKK", "SEK", "NOK", "TRY", "JPY", "AUD", "CAD"]
TIPI = ["Spesa corrente", "Tasse", "Assicurazione", "Investimento", "Entrata", "Giroconto"]
TIPI_USCITA = ["Spesa corrente", "Tasse", "Assicurazione", "Investimento", "Giroconto"]
MESI = ["Gennaio", "Febbraio", "Marzo", "Aprile", "Maggio", "Giugno", "Luglio", "Agosto",
        "Settembre", "Ottobre", "Novembre", "Dicembre"]

CATEGORIE_INIZIALI = [  # nome, tipo, icona
    ("Casa e utenze", "Spesa corrente", "🏠"),
    ("Spesa alimentare", "Spesa corrente", "🛒"),
    ("Ristoranti e bar", "Spesa corrente", "🍽️"),
    ("Auto e moto", "Spesa corrente", "🚗"),
    ("Viaggi e vacanze", "Spesa corrente", "✈️"),
    ("Salute e benessere", "Spesa corrente", "🩺"),
    ("Sport e palestra", "Spesa corrente", "🏋️"),
    ("Abbigliamento e cura della persona", "Spesa corrente", "👔"),
    ("Abbonamenti e digitale", "Spesa corrente", "📺"),
    ("Vino e cantina", "Spesa corrente", "🍷"),
    ("Regali e donazioni", "Spesa corrente", "🎁"),

    ("Contanti", "Spesa corrente", "💵"),
    ("Commissioni bancarie", "Tasse", "🏦"),   # addebiti bancari: con le tasse, non tra le spese correnti
    ("Altro", "Spesa corrente", "📦"),
    ("Tasse e imposte", "Tasse", "🏛️"),
    # premi assicurativi: né spese correnti, né tasse, né investimenti
    ("Assicurazioni", "Assicurazione", "🛡️"),                # protezione: LTC, viaggio, sport, auto, casa
    ("Polizze vita e previdenza", "Assicurazione", "☂️"),   # polizze vita/risparmio, PIP in forma assicurativa
    ("Investimenti", "Investimento", "📈"),
    ("Stipendio", "Entrata", "💼"),
    ("Rimborsi", "Entrata", "↩️"),
    ("Rendite finanziarie", "Entrata", "💹"),
    ("Altre entrate", "Entrata", "➕"),
    ("Giroconto", "Giroconto", "🔁"),
    ("Disinvestimenti", "Giroconto", "🔄"),
]
METODI_INIZIALI = [  # nome, tipo, attivo
    ("Bonifico", "Conto", 1), ("Carta Fineco", "Carta", 1), ("Carta K&H", "Carta", 1),
    ("Carta Wise", "Carta", 1), ("Bancomat", "Carta", 1), ("Contanti", "Contanti", 1),
    ("Assegno", "Conto", 0), ("Visa (storico)", "Carta", 0), ("Carta (storico)", "Carta", 0),
    ("Dossier titoli Fineco", "Conto", 1),
]
# Nomi delle colonne del vecchio file Excel -> metodo
ALIAS_METODI = {"VISA": "Visa (storico)", "CARTA": "Carta (storico)", "BONIFICO": "Bonifico",
                "CARTA FINECO": "Carta Fineco", "CARTA K&H": "Carta K&H", "CARTA WISE": "Carta Wise",
                "BANCOMAT": "Bancomat", "ASSEGNO": "Assegno", "CONTANTI": "Contanti"}

SCHEMA = """
CREATE TABLE IF NOT EXISTS pat_categorie (
    id      INTEGER PRIMARY KEY AUTOINCREMENT,
    nome    TEXT NOT NULL UNIQUE,
    tipo    TEXT NOT NULL,
    icona   TEXT,
    ordine  INTEGER DEFAULT 0,
    attiva  INTEGER DEFAULT 1
);
CREATE TABLE IF NOT EXISTS pat_metodi (
    id      INTEGER PRIMARY KEY AUTOINCREMENT,
    nome    TEXT NOT NULL UNIQUE,
    tipo    TEXT,
    ordine  INTEGER DEFAULT 0,
    attivo  INTEGER DEFAULT 1
);
CREATE TABLE IF NOT EXISTS pat_movimenti (
    id            INTEGER PRIMARY KEY AUTOINCREMENT,
    data          TEXT NOT NULL,
    descrizione   TEXT NOT NULL,
    importo       REAL NOT NULL,
    categoria_id  INTEGER REFERENCES pat_categorie(id),
    metodo_id     INTEGER REFERENCES pat_metodi(id),
    note          TEXT,
    origine       TEXT DEFAULT 'manuale',
    creato        TEXT DEFAULT (datetime('now','localtime'))
);
CREATE INDEX IF NOT EXISTS idx_pat_mov_data ON pat_movimenti(data);
-- rimborsi collegati a una spesa (FASI, amici che ti restituiscono la loro parte…): la spesa resta registrata
-- per intero, il rimborso la riduce e nelle analisi conta nel mese della spesa
CREATE TABLE IF NOT EXISTS pat_rimborsi (
    id           INTEGER PRIMARY KEY AUTOINCREMENT,
    rimborso_id  INTEGER NOT NULL,
    spesa_id     INTEGER NOT NULL,
    importo      REAL NOT NULL,          -- parte del rimborso che riduce questa spesa (positiva)
    origine      TEXT DEFAULT 'manuale',
    creato       TEXT DEFAULT (datetime('now','localtime')),
    UNIQUE (rimborso_id, spesa_id)
);
-- versamenti che non passano dai tuoi conti (TFR, contributi dell'azienda e tuoi trattenuti in busta paga):
-- servono solo a calcolare il rendimento reale dei fondi pensione
CREATE TABLE IF NOT EXISTS pat_contributi (
    id        INTEGER PRIMARY KEY AUTOINCREMENT,
    istituto  TEXT NOT NULL,
    data      TEXT NOT NULL,
    importo   REAL NOT NULL,
    dettaglio TEXT,
    creato    TEXT DEFAULT (datetime('now','localtime')),
    UNIQUE (istituto, data, importo, dettaglio)
);
-- coppie che hai confermato NON essere doppioni
CREATE TABLE IF NOT EXISTS pat_non_doppioni (
    id_a  INTEGER NOT NULL,
    id_b  INTEGER NOT NULL,
    PRIMARY KEY (id_a, id_b)
);
"""


def init_db(conn):
    conn.executescript(SCHEMA)
    patrimonio.init_db(conn)
    posizioni.init_db(conn)
    rendimenti.init_db(conn)
    fasi.init_db(conn)
    # categorie iniziali (anche quelle aggiunte dopo la prima installazione)
    esistenti = {r[0] for r in conn.execute("SELECT nome FROM pat_categorie")}
    conn.executemany("INSERT INTO pat_categorie (nome, tipo, icona, ordine) VALUES (?,?,?,?)",
                     [(n, t, i, k) for k, (n, t, i) in enumerate(CATEGORIE_INIZIALI) if n not in esistenti])
    if not conn.execute("SELECT COUNT(*) FROM pat_metodi").fetchone()[0]:
        conn.executemany("INSERT INTO pat_metodi (nome, tipo, attivo, ordine) VALUES (?,?,?,?)",
                         [(n, t, a, k) for k, (n, t, a) in enumerate(METODI_INIZIALI)])
    # metodi aggiunti dopo la prima installazione (es. il dossier titoli Fineco)
    gia = {r[0] for r in conn.execute("SELECT nome FROM pat_metodi")}
    conn.executemany("INSERT INTO pat_metodi (nome, tipo, attivo, ordine) VALUES (?,?,?,?)",
                     [(n, t, a, k) for k, (n, t, a) in enumerate(METODI_INIZIALI) if n not in gia])
    colonne = {r[1] for r in conn.execute("PRAGMA table_info(pat_movimenti)")}
    if "confermato" not in colonne:
        # controlli che hai già verificato per questo movimento (es. "inv", "disinv"): non vengono più proposti
        conn.execute("ALTER TABLE pat_movimenti ADD COLUMN confermato TEXT")
    if "banca" not in {r[1] for r in conn.execute("PRAGMA table_info(pat_metodi)")}:
        # banca di ogni metodo di pagamento (modificabile in ⚙️ Categorie e metodi); SDD = addebiti su Fineco
        conn.execute("ALTER TABLE pat_metodi ADD COLUMN banca TEXT")
        for mid, nome in conn.execute("SELECT id, nome FROM pat_metodi").fetchall():
            b = "Fineco" if nome.strip().upper() == "SDD" else istituto_di(nome, "")
            if b in ("Fineco", "K&H", "Mediobanca Premier", "Wise"):
                conn.execute("UPDATE pat_metodi SET banca=? WHERE id=?", (b, mid))
    # giroconti registrati per errore tra due conti K&H (cambio fiorini ↔ euro): non escono dalla banca
    conn.execute("""DELETE FROM pat_movimenti WHERE note='Giroconto dal controllo incrociato'
                    AND categoria_id IN (SELECT id FROM pat_categorie WHERE nome='Giroconto')
                    AND metodo_id IN (SELECT id FROM pat_metodi WHERE nome='Conto K&H')
                    AND (UPPER(descrizione) LIKE '%TVEZET%' OR descrizione LIKE '%SAJÁT SZÁMLÁK%'
                         OR descrizione LIKE '%SAJAT SZAMLAK%')""")
    if "banca" not in colonne:
        # banca da cui è passato il movimento (dagli estratti): serve a distinguere i bonifici Fineco da quelli K&H
        conn.execute("ALTER TABLE pat_movimenti ADD COLUMN banca TEXT")
    for nome, tipo in (("valuta", "TEXT"), ("importo_valuta", "REAL")):
        if nome not in colonne:   # spese pagate in un'altra valuta: importo originale (l'importo resta in €)
            conn.execute(f"ALTER TABLE pat_movimenti ADD COLUMN {nome} {tipo}")


def _migrazione_assicurazioni() -> None:
    """v3: i premi assicurativi diventano un tipo a sé (non spese correnti, non investimenti)."""
    db.esegui("UPDATE pat_categorie SET tipo='Assicurazione' WHERE nome IN ('Assicurazioni', ?)",
              (regole.CAT_POLIZZE_VITA,))
    if db.leggi_valore("SELECT valore FROM app_meta WHERE chiave='pat_assicurazioni_v1'") is not None:
        return
    righe = db.leggi("""SELECT m.id, m.descrizione, m.importo, c.nome AS categoria, c.tipo
                        FROM pat_movimenti m JOIN pat_categorie c ON c.id = m.categoria_id
                        WHERE c.tipo IN ('Investimento', 'Spesa corrente', 'Assicurazione')""")
    cid = _ids("pat_categorie")
    modifiche = []
    for r in righe:
        nuova = regole.categoria_assicurativa(r["descrizione"])
        if nuova and nuova != r["categoria"] and nuova in cid:
            modifiche.append((cid[nuova], r["id"]))
    if modifiche:
        db.backup(f"prima_assicurazioni_{datetime.now():%Y%m%d_%H%M}.db")
        with db.connessione() as conn:
            conn.executemany("UPDATE pat_movimenti SET categoria_id=? WHERE id=?", modifiche)
    db.esegui("INSERT OR REPLACE INTO app_meta (chiave, valore) VALUES ('pat_assicurazioni_v1', ?)",
              (f"{len(modifiche)} movimenti ricategorizzati il {date.today():%d/%m/%Y}",))


def _migrazione_fondo_anima() -> None:
    anima = patrimonio.ISTITUTO_ANIMA
    righe = db.leggi("""SELECT v.id, v.istituto_id, v.data FROM pat_valori v JOIN pat_istituti i ON i.id=v.istituto_id
                        WHERE i.nome='Mediobanca Premier' AND v.voce='Fondo pensione / TFR'""")
    with db.connessione() as conn:
        conn.execute("UPDATE pat_contributi SET istituto=? WHERE istituto='Mediobanca Premier'", (anima,))
        conn.execute("UPDATE pat_valori SET dettaglio='Fondo pensione Arti & Mestieri' "
                     "WHERE dettaglio LIKE 'Mediobanca Premier Fondo Pensione%'")
        if not righe:
            return
        conn.execute("INSERT OR IGNORE INTO pat_istituti (nome) VALUES (?)", (anima,))
        aid = conn.execute("SELECT id FROM pat_istituti WHERE nome=?", (anima,)).fetchone()[0]
        for r in righe:
            # se il fondo ha già una fotografia propria in quella data, tengo quella
            gia = conn.execute("SELECT 1 FROM pat_valori WHERE istituto_id=? AND data=? AND voce='Fondo pensione / TFR'",
                               (aid, r["data"])).fetchone()
            if gia:
                conn.execute("DELETE FROM pat_valori WHERE id=?", (r["id"],))
            else:
                conn.execute("UPDATE pat_valori SET istituto_id=? WHERE id=?", (aid, r["id"]))


def _migrazioni() -> None:
    """Modifiche una tantum ai dati già registrati (con copia di sicurezza prima)."""
    # v2: le commissioni bancarie sono addebiti, non spese correnti
    db.esegui("UPDATE pat_categorie SET tipo='Tasse' WHERE nome='Commissioni bancarie' AND tipo!='Tasse'")
    _migrazione_assicurazioni()
    # v5: rimborsi/vendite di titoli registrati come giroconto (vecchie importazioni) -> disinvestimenti
    if db.leggi_valore("SELECT valore FROM app_meta WHERE chiave='pat_disinv_v1'") is None:
        cid = _ids("pat_categorie")
        righe = db.leggi("""SELECT m.id, m.descrizione FROM pat_movimenti m JOIN pat_categorie c ON c.id=m.categoria_id
                            WHERE c.nome='Giroconto'""")
        da_spostare = [(cid["Disinvestimenti"], r["id"]) for r in righe
                       if regole.e_disinvestimento(r["descrizione"]) and "GIROCONTO" not in r["descrizione"].upper()]
        if da_spostare and "Disinvestimenti" in cid:
            with db.connessione() as conn:
                conn.executemany("UPDATE pat_movimenti SET categoria_id=? WHERE id=?", da_spostare)
        db.esegui("INSERT OR REPLACE INTO app_meta (chiave, valore) VALUES ('pat_disinv_v1', ?)",
                  (f"{len(da_spostare)} movimenti spostati il {date.today():%d/%m/%Y}",))
    # v6: il fondo pensione aderito tramite Mediobanca è il fondo Arti & Mestieri di Anima: istituto a sé
    _migrazione_fondo_anima()
    # v4: i rimborsi FASI già applicati diventano rimborsi collegati alle spese
    db.esegui("""INSERT OR IGNORE INTO pat_rimborsi (rimborso_id, spesa_id, importo, origine)
                 SELECT rimborso_id, spesa_id, SUM(liquidato), 'FASI' FROM pat_fasi
                 WHERE spesa_id IS NOT NULL AND rimborso_id IS NOT NULL GROUP BY rimborso_id, spesa_id""")
    fatto = db.leggi_valore("SELECT valore FROM app_meta WHERE chiave='pat_rettifiche_v1'")
    if fatto is not None:
        return
    righe = db.leggi("""SELECT m.id, m.descrizione, m.importo, c.nome AS categoria, c.tipo
                        FROM pat_movimenti m JOIN pat_categorie c ON c.id = m.categoria_id""")
    cid = _ids("pat_categorie")
    modifiche = []
    for r in righe:
        if r["tipo"] == "Entrata" and r["categoria"] != "Rendite finanziarie" and r["importo"] > 0:
            nuova = regole.categoria_rettifica(r["descrizione"], entrata=True)
        elif r["tipo"] == "Tasse" and r["importo"] > 0:
            nuova = regole.categoria_rettifica(r["descrizione"], entrata=False)
        else:
            nuova = None
        if nuova and nuova in cid:
            modifiche.append((cid[nuova], -abs(r["importo"]), r["id"]))
    if modifiche:
        db.backup(f"prima_rettifiche_{datetime.now():%Y%m%d_%H%M}.db")
        with db.connessione() as conn:
            conn.executemany("UPDATE pat_movimenti SET categoria_id=?, importo=? WHERE id=?", modifiche)
    db.esegui("INSERT OR REPLACE INTO app_meta (chiave, valore) VALUES ('pat_rettifiche_v1', ?)",
              (f"{len(modifiche)} movimenti convertiti il {date.today():%d/%m/%Y}",))


# ==========================================================================
# Utilità
# ==========================================================================
def _euro(x) -> str:
    if x is None or pd.isna(x):
        return ""
    return f"€ {x:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _euro0(x) -> str:
    return f"€ {x:,.0f}".replace(",", ".")


def _flash(msg: str, icona: str = "✅") -> None:
    st.session_state.setdefault("_pat_flash", []).append((msg, icona))


def _mostra_flash() -> None:
    for msg, icona in st.session_state.pop("_pat_flash", []):
        st.toast(msg, icon=icona)


def _categorie(solo_attive=True) -> list[dict]:
    filtro = "WHERE attiva=1" if solo_attive else ""
    return db.leggi(f"SELECT * FROM pat_categorie {filtro} ORDER BY ordine, nome")


def _metodi(solo_attivi=True) -> list[dict]:
    filtro = "WHERE attivo=1" if solo_attivi else ""
    return db.leggi(f"SELECT * FROM pat_metodi {filtro} ORDER BY ordine, nome")


def _etichetta_cat(c: dict) -> str:
    return f"{c['icona'] or ''} {c['nome']}".strip()


def esercente(descrizione: str) -> str:
    """Parte della descrizione che identifica l'esercente (prima di ' - ')."""
    return (descrizione or "").split(" - ")[0].strip().upper()


def suggerisci_categoria(descrizione: str) -> str | None:
    """Categoria più usata in passato per lo stesso esercente, altrimenti regole generiche."""
    chiave = esercente(descrizione)
    if not chiave:
        return None
    if cat := regole.categoria_assicurativa(descrizione):
        return cat
    if regole.e_investimento(descrizione):
        return "Investimenti"
    # prova con l'esercente intero, poi togliendo una parola alla volta dalla fine
    # (es. "COLLE SAN GIUSEPPE ALSENO" -> "COLLE SAN GIUSEPPE"), escluse le entrate
    parole = chiave.split()
    for n in range(len(parole), 0, -1):
        prova = " ".join(parole[:n])
        if len(prova) < 4:
            break
        righe = db.leggi("""SELECT c.nome FROM pat_movimenti m JOIN pat_categorie c ON c.id=m.categoria_id
                            WHERE c.tipo != 'Entrata' AND (upper(m.descrizione)=? OR upper(m.descrizione) LIKE ?)
                            ORDER BY m.data DESC LIMIT 50""", (prova, prova + " %"))
        if righe:
            return Counter(r["nome"] for r in righe).most_common(1)[0][0]
    return regole.categoria_da_regole(descrizione)


def movimenti_df() -> pd.DataFrame:
    df = db.leggi_df("""SELECT m.id, m.data, m.descrizione, m.importo, c.nome AS categoria, c.tipo,
                               me.nome AS metodo, m.note, m.origine, m.confermato, m.valuta, m.importo_valuta,
                               m.banca
                        FROM pat_movimenti m
                        LEFT JOIN pat_categorie c ON c.id=m.categoria_id
                        LEFT JOIN pat_metodi me ON me.id=m.metodo_id
                        ORDER BY m.data DESC, m.id DESC""")
    df["data"] = pd.to_datetime(df["data"], errors="coerce")
    df["anno"] = df["data"].dt.year
    df["mese"] = df["data"].dt.month
    df["tipo"] = df["tipo"].fillna("Spesa corrente")
    return df


def per_competenza(df: pd.DataFrame) -> pd.DataFrame:
    """Vista per le analisi: un rimborso collegato a una spesa conta nel mese della spesa e la riduce.
    Ogni rimborso viene diviso tra le spese a cui è collegato (righe con 'collegato_a' = id della spesa);
    l'eventuale parte non collegata resta alla sua data."""
    d = df.copy()
    d["collegato_a"] = pd.NA
    if d.empty:
        return d
    link = db.leggi_df("SELECT rimborso_id, spesa_id, importo FROM pat_rimborsi")
    if link.empty:
        return d
    per_id = d.set_index("id")
    nuove, via = [], set()
    for rid, gruppo in link.groupby("rimborso_id"):
        if rid not in per_id.index:
            continue
        r = per_id.loc[rid]
        segno = -1 if r["importo"] < 0 or r["tipo"] != "Entrata" else 1
        resto = abs(r["importo"])
        for _, l in gruppo.iterrows():
            if l["spesa_id"] not in per_id.index:
                continue
            spesa = per_id.loc[l["spesa_id"]]
            x = r.copy()
            x["importo"] = -abs(l["importo"])
            x["categoria"], x["tipo"] = spesa["categoria"], spesa["tipo"]
            x["data"], x["anno"], x["mese"] = spesa["data"], spesa["anno"], spesa["mese"]
            x["collegato_a"] = l["spesa_id"]
            nuove.append(x.rename(rid))
            resto -= abs(l["importo"])
        via.add(rid)
        if resto > 0.01:
            x = r.copy()
            x["importo"] = resto * (-1 if r["tipo"] != "Entrata" else 1)
            nuove.append(x.rename(rid))
    if not via:
        return d
    agg = pd.DataFrame(nuove).reset_index().rename(columns={"index": "id"})
    return pd.concat([d[~d["id"].isin(via)], agg], ignore_index=True).sort_values(
        ["data", "id"], ascending=False, ignore_index=True)


def investimento_netto(x: pd.DataFrame) -> float:
    """Investito − disinvestito (le rendite finanziarie sono entrate e qui non contano)."""
    return x[x["tipo"] == "Investimento"]["importo"].sum() - x[x["categoria"] == "Disinvestimenti"]["importo"].sum()


def istituto_di(metodo, descrizione) -> str:
    """Banca/istituto di un movimento, dal metodo di pagamento (e dalla descrizione per i casi ambigui)."""
    m, d = str(metodo or "").upper(), str(descrizione or "").upper()
    if "MEDIOBANCA" in m or re.search(r"\bMEDI\b|MEDIOBANCA", d):
        return "Mediobanca Premier"
    if "K&H" in m or re.search(r"\bKBC\b|K&H", d):
        return "K&H"
    if "WISE" in m:
        return "Wise"
    if "FINECO" in m or m in ("BONIFICO", "BANCOMAT", "SDD") or "FINECO" in d:
        return "Fineco"
    return m.title() or "Altro"


def _mappa_tipi() -> dict:
    return {c["nome"]: c["tipo"] for c in _categorie(False)}


def segno_categoria(nome: str, tipi: dict | None = None) -> int:
    """+1 se un importo positivo è un'uscita (spesa, tassa, investimento), -1 se è denaro che arriva
    (entrata, disinvestimento). Le rettifiche hanno importo negativo nella loro categoria."""
    tipi = tipi if tipi is not None else _mappa_tipi()
    return -1 if tipi.get(nome) == "Entrata" or nome == "Disinvestimenti" else 1


def importo_firmato(importo: float, verso: str | None, categoria: str, tipi: dict | None = None) -> float:
    """Importo da registrare: `importo` è la cifra (positiva) dell'estratto, `verso` dice se il denaro è
    uscito o entrato. Un'entrata in una categoria di spesa (es. sconto sul canone) diventa negativa, così
    riduce la spesa; un'uscita in una categoria di entrata (es. ritenuta su un dividendo) riduce l'entrata."""
    if not verso:
        return round(float(importo), 2)
    netto = abs(float(importo)) * (1 if verso == "uscita" else -1)
    return round(netto * segno_categoria(categoria, tipi), 2)


def _ids(tabella: str) -> dict:
    return {r["nome"]: r["id"] for r in db.leggi(f"SELECT id, nome FROM {tabella}")}


GIORNI_DOPPIONE = 3


def possibili_doppioni(nuovi: pd.DataFrame) -> list[str | None]:
    """Per ogni riga di `nuovi` (colonne data, importo, categoria) cerca un movimento già registrato con lo
    stesso importo, lo stesso tipo (spesa, tassa, investimento, entrata…) e data entro 3 giorni, anche se descrizione o metodo
    sono diversi. Ogni movimento esistente può 'coprire' una sola riga nuova."""
    if nuovi.empty:
        return []
    tipi = {c["nome"]: c["tipo"] for c in _categorie(False)}
    esistenti = db.leggi_df("""SELECT m.id, m.data, m.descrizione, m.importo, c.tipo AS tipo_cat, me.nome AS metodo
                               FROM pat_movimenti m LEFT JOIN pat_categorie c ON c.id=m.categoria_id
                               LEFT JOIN pat_metodi me ON me.id=m.metodo_id
                               WHERE m.data BETWEEN ? AND ?""",
                            ((pd.to_datetime(nuovi["data"]).min() - pd.Timedelta(days=GIORNI_DOPPIONE)).date().isoformat(),
                             (pd.to_datetime(nuovi["data"]).max() + pd.Timedelta(days=GIORNI_DOPPIONE)).date().isoformat()))
    # indice per (centesimi, entrata) -> lista di (data, id, testo): ricerca veloce anche su migliaia di righe
    indice: dict = {}
    for e in esistenti.itertuples():
        chiave = (round(e.importo * 100), e.tipo_cat or "Spesa corrente")
        indice.setdefault(chiave, []).append((pd.to_datetime(e.data), e.id,
                                              f"{pd.to_datetime(e.data):%d/%m} {e.descrizione} ({e.metodo or '-'})"))
    usati, risultato = set(), []
    for r in nuovi.itertuples():
        giorno = pd.to_datetime(r.data)
        cat = getattr(r, "categoria", None)
        importo = importo_firmato(r.importo or 0, getattr(r, "verso", None), cat, tipi)
        chiave = (round(importo * 100), tipi.get(cat, "Spesa corrente"))
        candidati = [(abs((d - giorno).days), i, t) for d, i, t in indice.get(chiave, [])
                     if i not in usati and abs((d - giorno).days) <= GIORNI_DOPPIONE]
        if not candidati:
            risultato.append(None)
        else:
            _, i, t = min(candidati)
            usati.add(i)
            risultato.append(t)
    return risultato


# ==========================================================================
# Intestazione con i numeri principali
# ==========================================================================
def _kpi(df: pd.DataFrame) -> None:
    oggi = date.today()
    spese = df[df["tipo"].isin(["Spesa corrente", "Tasse"])]
    anno = spese[spese["anno"] == oggi.year]
    mese = anno[anno["mese"] == oggi.month]
    prec = spese[spese["anno"] == oggi.year - 1]
    mesi_completi = max(oggi.month - 1, 1)
    completi = anno[anno["mese"] <= mesi_completi]

    def medie(x, mesi):
        return x[x["tipo"] == "Spesa corrente"]["importo"].sum() / mesi, x["importo"].sum() / mesi

    media_c, media_t = medie(completi, mesi_completi)
    prec_c, prec_t = medie(prec, 12) if len(prec) else (None, None)

    def delta(v, rif):
        return f"{(v - rif) / rif:+.1%} vs {oggi.year - 1}".replace(".", ",") if rif else None

    entrate = df[(df["tipo"] == "Entrata") & (df["anno"] == oggi.year)]["importo"].sum()
    aiuto_media = f"Media dei {mesi_completi} mesi completi del {oggi.year} (il mese in corso è escluso)"
    c = st.columns(5)
    c[0].metric(f"🧾 Spese di {MESI[oggi.month - 1].lower()}", _euro0(mese["importo"].sum()),
                help="Spese correnti + tasse e addebiti del mese in corso")
    c[1].metric(f"📅 Spese {oggi.year}", _euro0(anno["importo"].sum()),
                help="Spese correnti + tasse e addebiti dall'inizio dell'anno")
    c[2].metric("📊 Media correnti", _euro0(media_c), delta(media_c, prec_c), delta_color="inverse",
                help=aiuto_media + ". Solo spese correnti: senza tasse, F24 e addebiti bancari.")
    c[3].metric("📊 Media con tasse", _euro0(media_t), delta(media_t, prec_t), delta_color="inverse",
                help=aiuto_media + ". Spese correnti + tasse (F24, bolli) + addebiti bancari.")
    c[4].metric(f"💰 Entrate {oggi.year}", _euro0(entrate))


# ==========================================================================
# Sezione: nuovo movimento
# ==========================================================================
def _al_cambio_descrizione(v: int) -> None:
    desc = st.session_state.get(f"pm_desc_{v}", "")
    cat = suggerisci_categoria(desc)
    if cat:
        cats = {c["nome"]: c for c in _categorie()}
        if cat in cats:
            tipo = cats[cat]["tipo"]
            st.session_state[f"pm_verso_{v}"] = ENTRATA if tipo == "Entrata" else USCITA
            st.session_state[f"pm_cat_{v}"] = _etichetta_cat(cats[cat])
            st.session_state[f"pm_sugg_{v}"] = cat


def sezione_nuovo() -> None:
    v = st.session_state.setdefault("pm_versione", 0)
    cats = _categorie()
    metodi = _metodi()
    st.session_state.setdefault(f"pm_verso_{v}", USCITA)
    verso = st.segmented_control("Tipo di movimento", [USCITA, ENTRATA], key=f"pm_verso_{v}",
                                 label_visibility="collapsed") or USCITA
    c1, c2 = st.columns([1, 3])
    data_mov = c1.date_input("Data", value=date.today(), format="DD/MM/YYYY", key=f"pm_data_{v}")
    c2.text_input("Descrizione", key=f"pm_desc_{v}", placeholder="es. ESSELUNGA - SPESA SETTIMANALE",
                  on_change=_al_cambio_descrizione, args=(v,),
                  help="Come nel tuo file: esercente, poi ' - ' e il dettaglio. "
                       "Premi Invio: la categoria viene proposta da sola in base alle spese passate.")
    cv, c3, c4, c5 = st.columns([0.7, 1, 1.4, 1.6])
    valuta = cv.selectbox("Valuta", VALUTE_SPESA, key=f"pm_val_{v}",
                          help="Per una spesa pagata in un'altra valuta: scrivi l'importo in quella valuta, "
                               "l'app lo converte in euro al cambio BCE del giorno. Quando caricherai "
                               "l'estratto conto, l'importo in euro verrà allineato a quello addebitato.")
    importo_val = c3.number_input(f"Importo {valuta}", min_value=0.0, step=1.0, format="%.2f", key=f"pm_imp_{v}")
    cambio = None
    if valuta == "EUR":
        importo = importo_val
    else:
        cambio = patrimonio.tasso_del_giorno(valuta, data_mov)
        importo = round(importo_val / cambio, 2) if cambio else 0.0
        if cambio:
            tasso_it = f"{cambio:,.4f}".replace(",", "X").replace(".", ",").replace("X", ".")
            c3.caption(f"= **{_euro(importo)}** · 1 € = {tasso_it} {valuta} (BCE)")
        else:
            c3.caption(f"⚠️ Cambio EUR/{valuta} non disponibile")
    opz_metodi = [m["nome"] for m in metodi]
    metodo = c4.selectbox("Metodo di pagamento", opz_metodi, key=f"pm_met_{v}")
    filtrate = [c for c in cats if (c["tipo"] == "Entrata") == (verso == ENTRATA)]
    etichette = [_etichetta_cat(c) for c in filtrate]
    if st.session_state.get(f"pm_cat_{v}") not in etichette:
        st.session_state.pop(f"pm_cat_{v}", None)
    scelta = c5.selectbox("Categoria", etichette, index=None, placeholder="Scegli…", key=f"pm_cat_{v}")
    if sugg := st.session_state.get(f"pm_sugg_{v}"):
        c5.caption(f"💡 Proposta in base alle spese passate: **{sugg}**")
    note = st.text_input("Note (facoltative)", key=f"pm_note_{v}")

    if st.button("💾 Salva movimento", type="primary", key=f"pm_salva_{v}"):
        desc = st.session_state.get(f"pm_desc_{v}", "").strip()
        errori = []
        if not desc:
            errori.append("la descrizione")
        if not importo:
            errori.append("l'importo")
        if not scelta:
            errori.append("la categoria")
        doppio = None
        if not errori:
            cat = filtrate[etichette.index(scelta)]
            doppio = possibili_doppioni(pd.DataFrame([{"data": data_mov, "importo": round(importo, 2),
                                                       "categoria": cat["nome"]}]))[0]
        if errori:
            st.error("Manca " + ", ".join(errori) + ".")
        elif doppio and st.session_state.get(f"pm_doppio_ok_{v}") != doppio:
            st.session_state[f"pm_doppio_ok_{v}"] = doppio
            st.warning(f"⚠️ C'è già un movimento dello stesso importo pochi giorni prima/dopo: **{doppio}**. "
                       "Se è un'altra spesa, premi di nuovo **💾 Salva movimento**.")
        else:
            nota = note.strip()
            if valuta != "EUR":
                nota = (f"Pagati {importo_val:,.2f} {valuta} (cambio BCE {cambio:,.4f})".replace(",", "X")
                        .replace(".", ",").replace("X", ".") + (f" · {nota}" if nota else ""))
            db.esegui("""INSERT INTO pat_movimenti (data, descrizione, importo, categoria_id, metodo_id, note,
                                                    valuta, importo_valuta)
                         VALUES (?,?,?,?,?,?,?,?)""",
                      (data_mov.isoformat(), desc.upper(), round(importo, 2), cat["id"],
                       _ids("pat_metodi").get(metodo), nota or None,
                       None if valuta == "EUR" else valuta, None if valuta == "EUR" else round(importo_val, 2)))
            _flash(f"Salvato: {desc.upper()} · {_euro(importo)}")
            st.session_state["pm_versione"] = v + 1
            st.rerun()

    st.divider()
    st.markdown("##### Ultimi movimenti inseriti")
    ultimi = db.leggi_df("""SELECT m.data AS Data, m.descrizione AS Descrizione, m.importo AS Importo,
                                   c.nome AS Categoria, me.nome AS Metodo
                            FROM pat_movimenti m LEFT JOIN pat_categorie c ON c.id=m.categoria_id
                            LEFT JOIN pat_metodi me ON me.id=m.metodo_id
                            ORDER BY m.id DESC LIMIT 10""")
    if ultimi.empty:
        st.info("Nessun movimento ancora. Puoi importare il tuo storico dalla sezione 📥 Importa / Esporta.")
    else:
        ultimi["Data"] = pd.to_datetime(ultimi["Data"]).dt.strftime("%d/%m/%Y")
        ultimi["Importo"] = ultimi["Importo"].map(_euro)
        st.dataframe(ultimi, hide_index=True, width="stretch")


# ==========================================================================
# Sezione: spese mensili
# ==========================================================================
FILTRI_MESE = {"Tutti": None, "🧾 Spese correnti": ["Spesa corrente"], "🏛️ Tasse e addebiti": ["Tasse"],
               "🛡️ Assicurazioni": ["Assicurazione"], "📈 Investimenti": ["Investimento", "Disinvestimenti"], "💰 Entrate": ["Entrata"], "🔁 Giroconti": ["Giroconto"]}


def sezione_mese(df: pd.DataFrame) -> None:
    if df.empty:
        st.info("Nessun movimento.")
        return
    oggi = date.today()
    periodi = sorted({(int(a), int(m)) for a, m in zip(df["anno"], df["mese"]) if not pd.isna(a)}, reverse=True)
    if (oggi.year, oggi.month) not in periodi:
        periodi.insert(0, (oggi.year, oggi.month))
    etichette = [f"{MESI[m - 1]} {a}" for a, m in periodi]
    c1, _ = st.columns([1, 3])
    scelta = c1.selectbox("Mese", etichette, index=0, key="psm_mese")
    anno, mese = periodi[etichette.index(scelta)]
    d = df[(df["anno"] == anno) & (df["mese"] == mese)]
    tot = {t: d[d["tipo"] == t]["importo"].sum() for t in TIPI}
    inv_netto = investimento_netto(d)
    disinv = d[d["categoria"] == "Disinvestimenti"]["importo"].sum()
    uscite = tot["Spesa corrente"] + tot["Tasse"] + tot["Assicurazione"] + inv_netto
    c = st.columns(5)
    c[0].metric("🧾 Spese correnti", _euro(tot["Spesa corrente"]))
    c[1].metric("🏛️ Tasse e addebiti", _euro(tot["Tasse"]), help="F24, bolli, imposte e addebiti bancari (canoni, commissioni)")
    c[2].metric("🛡️ Assicurazioni", _euro(tot["Assicurazione"]),
                help="Premi di polizze vita e previdenza (es. Generali, P-Plan) e di coperture assicurative")
    c[3].metric("📈 Investimenti netti", _euro(inv_netto),
                help=f"Investito {_euro(tot['Investimento'])} − disinvestito {_euro(disinv)}")
    c[4].metric("Σ Totale uscite", _euro(uscite),
                help="Spese correnti + tasse e addebiti + assicurazioni + investimenti netti")
    extra = []
    if tot["Entrata"]:
        extra.append(f"💰 entrate **{_euro(tot['Entrata'])}**")
        extra.append(f"🐷 risparmio **{_euro(tot['Entrata'] - tot['Spesa corrente'] - tot['Tasse'])}**")
    rett = d[(d["importo"] < 0) & (d["tipo"] != "Entrata") & (d["categoria"] != "Giroconto")]
    if len(rett):
        extra.append(f"↩️ già al netto di {len(rett)} rettifiche (sconti, rimborsi FASI…) per "
                     f"**{_euro(-rett['importo'].sum())}**")
    if extra:
        st.markdown(" · ".join(extra))

    filtro = st.segmented_control("Mostra", list(FILTRI_MESE), default="Tutti", key=f"psm_filtro",
                                  label_visibility="collapsed") or "Tutti"
    vista = d if FILTRI_MESE[filtro] is None else d[d["tipo"].isin(FILTRI_MESE[filtro])
                                                    | d["categoria"].isin(FILTRI_MESE[filtro])]
    if filtro == "🔁 Giroconti":
        vista = vista[vista["categoria"] != "Disinvestimenti"]
    # una riga per spesa con il solo costo residuo: i rimborsi collegati non compaiono a parte
    rimb = d[d["collegato_a"].notna()].groupby("collegato_a")["importo"].sum()
    vista = vista[vista["collegato_a"].isna()].sort_values(["data", "id"], ascending=False).copy()
    vista["rimborsato"] = pd.to_numeric(vista["id"].map(lambda i: -rimb.get(i, 0.0) or None), errors="coerce")
    vista["pagato"] = vista["importo"].where(vista["rimborsato"].notna())
    vista["importo"] = vista["importo"] - vista["rimborsato"].fillna(0)
    vista["descrizione"] = [("↩️ " if pd.notna(r) else "") + x for x, r in zip(vista["descrizione"], vista["rimborsato"])]
    totale_vista = investimento_netto(vista) if filtro == "📈 Investimenti" else vista["importo"].sum()
    st.markdown(f"**{len(vista)}** movimenti" + ("" if filtro == "Tutti" else
                                                 f" · totale **{_euro(totale_vista)}**"
                                                 + (" netto" if filtro == "📈 Investimenti" else ""))
                + (f" · ↩️ {int(vista['rimborsato'].notna().sum())} spese ridotte da rimborsi collegati"
                   if vista["rimborsato"].notna().any() else ""))
    tabella = vista[["data", "descrizione", "importo", "pagato", "rimborsato", "categoria", "metodo", "note"]].copy()
    tabella["note"] = tabella["note"].fillna("")
    if tabella["rimborsato"].isna().all():
        tabella = tabella.drop(columns=["pagato", "rimborsato"])
    else:   # celle vuote (non "None") per le righe senza rimborsi
        for k in ("pagato", "rimborsato"):
            tabella[k] = tabella[k].map(lambda x: "" if pd.isna(x) else _euro(x).replace("€ ", ""))
    evento = st.dataframe(
        tabella, hide_index=True, width="stretch", height=min(38 + 35 * len(tabella), 640),
        on_select="rerun", selection_mode="single-row", key=f"psm_tab_{anno}_{mese}_{filtro}",
        column_config={"data": st.column_config.DateColumn("Data", format="DD/MM/YYYY", width=100),
                       "descrizione": st.column_config.TextColumn("Descrizione", width="large"),
                       "importo": st.column_config.NumberColumn("Importo €", format="localized", step=0.01,
                                                                help="Per le spese rimborsate: costo residuo"),
                       "pagato": st.column_config.TextColumn("Pagato €", width=90),
                       "rimborsato": st.column_config.TextColumn("Rimborsato €", width=100),
                       "categoria": "Categoria", "metodo": "Metodo", "note": "Note"})
    st.caption("Seleziona una riga (casella a sinistra) per vederne il dettaglio o collegarle un rimborso.")
    scelta_id = None
    if evento and evento.selection.rows:
        scelta_id = int(vista.iloc[evento.selection.rows[0]]["id"])
        _dettaglio_rimborsi(scelta_id)
    _collega_rimborso(scelta_id)
    _collega_multiplo()
    _elenco_collegamenti()
    if filtro in ("Tutti", "🧾 Spese correnti") and tot["Spesa corrente"]:
        per_cat = d[d["tipo"] == "Spesa corrente"].groupby("categoria")["importo"].sum().sort_values(ascending=False)
        with st.expander("Spese correnti del mese per categoria"):
            st.dataframe(pd.DataFrame({"Categoria": per_cat.index, "Totale": per_cat.map(_euro).values,
                                       "Quota": (per_cat / per_cat.sum()).map(
                                           lambda x: f"{x:.1%}".replace(".", ",")).values}),
                         hide_index=True, width="stretch")
    st.caption("Per correggere un movimento usa la sezione 📋 Movimenti.")


# ==========================================================================
# Rimborsi collegati alle spese
# ==========================================================================
def _dettaglio_rimborsi(spesa_id: int) -> None:
    spesa = db.leggi("""SELECT m.id, m.data, m.descrizione, m.importo, c.nome AS categoria, c.tipo FROM pat_movimenti m
                        JOIN pat_categorie c ON c.id=m.categoria_id WHERE m.id=?""", (spesa_id,))
    if not spesa:
        return
    spesa = spesa[0]
    legami = db.leggi("""SELECT l.id AS lid, l.importo AS collegato, l.origine, m.data, m.descrizione, m.importo
                         FROM pat_rimborsi l JOIN pat_movimenti m ON m.id = l.rimborso_id
                         WHERE l.spesa_id=? ORDER BY m.data""", (spesa_id,))
    if not legami:
        if spesa["importo"] > 0 and spesa["tipo"] != "Entrata":
            st.info(f"**{spesa['descrizione']}** · {_euro(spesa['importo'])}: nessun rimborso collegato. "
                    "Puoi collegarne uno qui sotto (🔗).")
        return
    righe = [{"Data": pd.to_datetime(spesa["data"]).strftime("%d/%m/%Y"), "Movimento": f"🧾 {spesa['descrizione']}",
              "Importo €": spesa["importo"], "Note": "spesa sostenuta"}]
    for l in legami:
        righe.append({"Data": pd.to_datetime(l["data"]).strftime("%d/%m/%Y"), "Movimento": f"↩️ {l['descrizione']}",
                      "Importo €": -l["collegato"],
                      "Note": ("rimborso FASI" if l["origine"] == "FASI" else "rimborso")
                              + (f" (parte di {_euro(abs(l['importo']))})" if abs(abs(l["importo"]) - l["collegato"]) > 0.01
                                 else "")})
    residuo = spesa["importo"] - sum(l["collegato"] for l in legami)
    righe.append({"Data": "", "Movimento": "= Costo residuo", "Importo €": residuo, "Note": ""})
    st.markdown(f"##### ↩️ Dettaglio: {spesa['descrizione']}")
    st.dataframe(pd.DataFrame(righe).style.format({"Importo €": _euro})
                 .apply(lambda r: ["font-weight:700" if r["Movimento"].startswith("=") else "" for _ in r], axis=1),
                 hide_index=True, width="stretch")
    with st.popover("🔗 Scollega un rimborso"):
        opz = {f"{pd.to_datetime(l['data']):%d/%m/%Y} {l['descrizione']} · {_euro(l['collegato'])}": l["lid"]
               for l in legami}
        quale = st.selectbox("Rimborso", list(opz), key=f"psm_scol_{spesa_id}")
        if st.button("Scollega", key=f"psm_scol_ok_{spesa_id}"):
            db.esegui("DELETE FROM pat_rimborsi WHERE id=?", (opz[quale],))
            _flash("Rimborso scollegato: ora conta di nuovo nel suo mese.", "🔗")
            st.rerun()


def _residuo_spesa(spesa_id: int, importo: float) -> float:
    gia = db.leggi_valore("SELECT COALESCE(SUM(importo),0) FROM pat_rimborsi WHERE spesa_id=?", (spesa_id,)) or 0
    return round(importo - gia, 2)


def _collega_rimborso(spesa_preselezionata: int | None) -> None:
    with st.expander("🔗 Collega un rimborso a una spesa", expanded=spesa_preselezionata is not None):
        st.caption("Per esempio un albergo pagato anche per gli amici: quando ti restituiscono la loro parte, "
                   "collega il loro bonifico alla spesa. La spesa resta registrata per intero, il rimborso la riduce "
                   "(anche se arriva in un altro mese) e nelle spese conta solo il **costo residuo**. Il rimborso "
                   "non viene più contato tra le entrate.")
        da = (date.today() - pd.Timedelta(days=400)).isoformat()
        spese = db.leggi("""SELECT m.id, m.data, m.descrizione, m.importo, c.nome AS categoria, c.id AS cid
                            FROM pat_movimenti m JOIN pat_categorie c ON c.id=m.categoria_id
                            WHERE c.tipo IN ('Spesa corrente','Tasse','Assicurazione') AND m.importo > 0 AND m.data >= ?
                            ORDER BY m.data DESC""", (da,))
        if not spese:
            st.info("Nessuna spesa negli ultimi 12 mesi.")
            return
        etich_spese = {f"{pd.to_datetime(x['data']):%d/%m/%Y} · {x['descrizione']} · {_euro(x['importo'])}": x
                       for x in spese}
        chiavi = list(etich_spese)
        indice = next((k for k, x in enumerate(spese) if x["id"] == spesa_preselezionata), None)
        k_sp = st.selectbox("Spesa", chiavi, index=indice, placeholder="Scegli la spesa rimborsata…",
                            key=f"psm_ls_{spesa_preselezionata}")
        if not k_sp:
            return
        spesa = etich_spese[k_sp]
        residuo = _residuo_spesa(spesa["id"], spesa["importo"])
        st.caption(f"Costo residuo attuale: **{_euro(residuo)}**")
        modo = st.segmented_control("Rimborso", ["Già registrato", "Registralo ora"], default="Già registrato",
                                    key=f"psm_lm_{spesa['id']}", label_visibility="collapsed") or "Già registrato"
        if modo == "Già registrato":
            cand = db.leggi("""SELECT m.id, m.data, m.descrizione, m.importo, c.tipo,
                                      ABS(m.importo) - COALESCE((SELECT SUM(l.importo) FROM pat_rimborsi l
                                                                 WHERE l.rimborso_id=m.id), 0) AS libero
                               FROM pat_movimenti m JOIN pat_categorie c ON c.id=m.categoria_id
                               WHERE m.data >= ? AND ((c.tipo='Entrata' AND c.nome IN ('Rimborsi','Altre entrate')
                                                       AND m.importo > 0)
                                                      OR (c.tipo IN ('Spesa corrente','Tasse','Assicurazione')
                                                          AND m.importo < 0))
                               ORDER BY m.data DESC""",
                            ((pd.to_datetime(spesa["data"]) - pd.Timedelta(days=120)).date().isoformat(),))
            cand = [x for x in cand if x["libero"] > 0.009]
            if not cand:
                st.info("Nessun rimborso libero registrato (da 4 mesi prima della spesa in poi). Se non è ancora "
                        "nell'app scegli "
                        "**Registralo ora** (quando caricherai l'estratto conto verrà riconosciuto).")
                return
            etich_r = {f"{pd.to_datetime(x['data']):%d/%m/%Y} · {x['descrizione']} · disponibili {_euro(x['libero'])}": x
                       for x in cand}
            k_r = st.selectbox("Rimborso ricevuto", list(etich_r), key=f"psm_lr_{spesa['id']}")
            rimb = etich_r[k_r]
            imp = st.number_input("Importo da collegare €", min_value=0.01, step=1.0, format="%.2f",
                                  value=float(max(0.01, min(rimb["libero"], max(residuo, 0.01)))),
                                  key=f"psm_li_{spesa['id']}_{rimb['id']}")
            if st.button("🔗 Collega", type="primary", key=f"psm_lok_{spesa['id']}"):
                with db.connessione() as conn:
                    conn.execute("""INSERT INTO pat_rimborsi (rimborso_id, spesa_id, importo) VALUES (?,?,?)
                                    ON CONFLICT (rimborso_id, spesa_id) DO UPDATE SET importo = excluded.importo""",
                                 (rimb["id"], spesa["id"], round(imp, 2)))
                _flash(f"Rimborso collegato: costo residuo {_euro(residuo - imp)}", "🔗")
                st.rerun()
        else:
            c1, c2, c3 = st.columns([1, 2, 1])
            data_r = c1.date_input("Data", value=date.today(), format="DD/MM/YYYY", key=f"psm_nd_{spesa['id']}")
            desc_r = c2.text_input("Descrizione", placeholder="es. BONIFICO DA MARIO ROSSI - QUOTA HOTEL",
                                   key=f"psm_nde_{spesa['id']}")
            imp = c3.number_input("Importo €", min_value=0.0, step=1.0, format="%.2f", key=f"psm_ni_{spesa['id']}")
            metodo = st.selectbox("Arrivato su", [m["nome"] for m in _metodi()], key=f"psm_nm_{spesa['id']}",
                                  help="Il conto su cui è arrivato il rimborso (per riconoscerlo nell'estratto)")
            if st.button("💾 Registra e collega", type="primary", key=f"psm_nok_{spesa['id']}",
                         disabled=not (desc_r.strip() and imp > 0)):
                with db.connessione() as conn:
                    cur = conn.execute("""INSERT INTO pat_movimenti (data, descrizione, importo, categoria_id,
                                          metodo_id, note) VALUES (?,?,?,?,?,?)""",
                                       (data_r.isoformat(), desc_r.strip().upper(), -round(imp, 2), spesa["cid"],
                                        _ids("pat_metodi").get(metodo), f"Rimborso di: {spesa['descrizione']}"))
                    conn.execute("INSERT INTO pat_rimborsi (rimborso_id, spesa_id, importo) VALUES (?,?,?)",
                                 (cur.lastrowid, spesa["id"], round(imp, 2)))
                _flash(f"Rimborso registrato e collegato: costo residuo {_euro(residuo - imp)}", "🔗")
                st.rerun()


def _rimborsi_liberi() -> list[dict]:
    """Entrate di tipo rimborso (e riduzioni di spesa) con una parte non ancora collegata."""
    da = (date.today() - pd.Timedelta(days=500)).isoformat()
    righe = db.leggi("""SELECT m.id, m.data, m.descrizione, m.importo, c.tipo,
                               ABS(m.importo) - COALESCE((SELECT SUM(l.importo) FROM pat_rimborsi l
                                                          WHERE l.rimborso_id=m.id), 0) AS libero
                        FROM pat_movimenti m JOIN pat_categorie c ON c.id=m.categoria_id
                        WHERE m.data >= ? AND ((c.tipo='Entrata' AND c.nome IN ('Rimborsi','Altre entrate')
                                                AND m.importo > 0)
                                               OR (c.tipo IN ('Spesa corrente','Tasse','Assicurazione')
                                                   AND m.importo < 0))
                        ORDER BY m.data DESC""", (da,))
    return [x for x in righe if x["libero"] > 0.009]


def _elenco_collegamenti() -> None:
    """Traccia di tutti i rimborsi collegati: quale rimborso, a quali spese, per quanto."""
    t = db.leggi_df("""SELECT r.id AS rid, r.data AS data_r, r.descrizione AS rimborso, r.importo AS importo_r,
                              s.id AS sid, s.data AS data_s, s.descrizione AS spesa, s.importo AS importo_s, l.importo AS collegato,
                              l.origine
                       FROM pat_rimborsi l JOIN pat_movimenti r ON r.id=l.rimborso_id
                       JOIN pat_movimenti s ON s.id=l.spesa_id ORDER BY r.data DESC, s.data""")
    if t.empty:
        return
    with st.expander(f"📒 Rimborsi collegati ({t['rid'].nunique()} rimborsi, {len(t)} spese)"):
        st.caption("Ogni rimborso con le spese che riduce. Un rimborso interamente collegato non compare più tra "
                   "quelli da scegliere: lo trovi qui. Per scollegarlo seleziona la spesa nella tabella del suo mese.")
        vista = pd.DataFrame({
            "Rimborso": [f"{pd.to_datetime(d):%d/%m/%Y} {x} ({_euro(abs(i))})"
                         for d, x, i in zip(t["data_r"], t["rimborso"], t["importo_r"])],
            "Spesa": [f"{pd.to_datetime(d):%d/%m/%Y} {x}" for d, x in zip(t["data_s"], t["spesa"])],
            "Spesa €": t["importo_s"], "Rimborsato €": t["collegato"],
            "Residuo spesa €": t["importo_s"] - t.groupby("sid")["collegato"].transform("sum"),
            "Origine": t["origine"].map(lambda o: {"FASI": "FASI", "file": "da file"}.get(o, "manuale"))})
        st.dataframe(vista, hide_index=True, width="stretch",
                     column_config={k: st.column_config.NumberColumn(k, format="localized", step=0.01)
                                    for k in ("Spesa €", "Rimborsato €", "Residuo spesa €")})


def _collega_multiplo() -> None:
    with st.expander("🔗 Un rimborso per più spese"):
        st.caption("Per esempio un bonifico che copre più spese (prelievi, quote di viaggio…): scegli il rimborso, "
                   "spunta le spese che copre e conferma una volta sola. Ogni spesa si riduce della parte indicata.")
        v = st.session_state.get("psm_mv", 0)
        modo = st.segmented_control("Rimborso", ["Già registrato", "Registralo ora"], default="Già registrato",
                                    key=f"psm_mm_{v}", label_visibility="collapsed") or "Già registrato"
        if modo == "Già registrato":
            liberi = _rimborsi_liberi()
            if not liberi:
                st.info("Nessun rimborso libero registrato: scegli **Registralo ora**.")
                return
            etich = {f"{pd.to_datetime(x['data']):%d/%m/%Y} · {x['descrizione']} · disponibili {_euro(x['libero'])}": x
                     for x in liberi}
            k = st.selectbox("Rimborso ricevuto", list(etich), index=None, placeholder="Scegli il rimborso…",
                             key=f"psm_mr_{v}")
            if not k:
                return
            rimb, disponibile, nuovo = etich[k], etich[k]["libero"], None
            giorno_rif = pd.to_datetime(rimb["data"]).date()
        else:
            c1, c2, c3 = st.columns([1, 2, 1])
            data_r = c1.date_input("Data", value=date.today(), format="DD/MM/YYYY", key=f"psm_md_{v}")
            desc_r = c2.text_input("Descrizione", placeholder="es. BONIFICO DAI GENITORI - CONTANTI", key=f"psm_mde_{v}")
            disponibile = c3.number_input("Importo €", min_value=0.0, step=1.0, format="%.2f", key=f"psm_mi_{v}")
            metodo = st.selectbox("Arrivato su", [m["nome"] for m in _metodi()], key=f"psm_mme_{v}")
            if not (desc_r.strip() and disponibile > 0):
                return
            rimb, nuovo, giorno_rif = None, (data_r, desc_r.strip().upper(), disponibile, metodo), data_r
        cerca = st.text_input("Cerca tra le spese", placeholder="es. RAZZONI", key=f"psm_mc_{v}")
        da = (giorno_rif - pd.Timedelta(days=365)).isoformat()
        a = (giorno_rif + pd.Timedelta(days=120)).isoformat()
        spese = db.leggi_df("""SELECT m.id, m.data, m.descrizione, m.importo, c.nome AS categoria,
                                      m.importo - COALESCE((SELECT SUM(l.importo) FROM pat_rimborsi l
                                                            WHERE l.spesa_id=m.id), 0) AS residuo
                               FROM pat_movimenti m JOIN pat_categorie c ON c.id=m.categoria_id
                               WHERE c.tipo IN ('Spesa corrente','Tasse','Assicurazione') AND m.importo > 0
                                 AND m.data BETWEEN ? AND ? ORDER BY m.data DESC""", (da, a))
        if cerca.strip():
            spese = spese[spese["descrizione"].str.contains(cerca.strip().upper(), regex=False, na=False)]
        spese = spese[spese["residuo"] > 0.009].head(200)
        if spese.empty:
            st.info("Nessuna spesa trovata.")
            return
        tab = pd.DataFrame({"collega": False, "Data": pd.to_datetime(spese["data"]).dt.strftime("%d/%m/%Y").values,
                            "Spesa": spese["descrizione"].values, "Categoria": spese["categoria"].values,
                            "Residuo €": spese["residuo"].round(2).values,
                            "Da collegare €": spese["residuo"].round(2).values})
        ed = st.data_editor(tab, hide_index=True, width="stretch", key=f"psm_me_{v}_{cerca}_{len(spese)}",
                            disabled=["Data", "Spesa", "Categoria", "Residuo €"],
                            column_config={"collega": st.column_config.CheckboxColumn("Collega", width="small"),
                                           "Spesa": st.column_config.TextColumn("Spesa", width="large"),
                                           "Residuo €": st.column_config.NumberColumn(format="localized", step=0.01),
                                           "Da collegare €": st.column_config.NumberColumn(
                                               format="localized", step=0.01, min_value=0.0)})
        scelte = ed[ed["collega"]]
        totale = float(scelte["Da collegare €"].sum())
        resta = disponibile - totale
        st.markdown(f"Selezionate **{len(scelte)}** spese per **{_euro(totale)}** su {_euro(disponibile)} del rimborso"
                    + (f" · ⚠️ supera il rimborso di {_euro(-resta)}" if resta < -0.009 else
                       f" · resta libero {_euro(resta)}" if resta > 0.009 else " · ✅ rimborso interamente collegato"))
        if st.button("🔗 Collega alle spese selezionate", type="primary", key=f"psm_mok_{v}",
                     disabled=scelte.empty or resta < -0.009):
            ids = spese["id"].values
            with db.connessione() as conn:
                if nuovo:
                    data_r, desc_r, imp_r, metodo = nuovo
                    cur = conn.execute("""INSERT INTO pat_movimenti (data, descrizione, importo, categoria_id,
                                          metodo_id, note) VALUES (?,?,?,?,?,?)""",
                                       (data_r.isoformat(), desc_r, round(imp_r, 2), _ids("pat_categorie")["Rimborsi"],
                                        _ids("pat_metodi").get(metodo), "Rimborso di più spese"))
                    rid = cur.lastrowid
                else:
                    rid = rimb["id"]
                for i, r in scelte.iterrows():
                    conn.execute("""INSERT INTO pat_rimborsi (rimborso_id, spesa_id, importo) VALUES (?,?,?)
                                    ON CONFLICT (rimborso_id, spesa_id) DO UPDATE SET importo = excluded.importo""",
                                 (rid, int(ids[i]), round(float(r["Da collegare €"]), 2)))
            _flash(f"Rimborso collegato a {len(scelte)} spese ({_euro(totale)})", "🔗")
            st.session_state["psm_mv"] = v + 1
            st.rerun()


# ==========================================================================
# Sezione: elenco movimenti (filtri + modifica)
# ==========================================================================
def doppioni_esistenti() -> pd.DataFrame:
    """Coppie di movimenti già registrati che sembrano la stessa operazione: stesso importo e verso, data entro
    3 giorni. Sono escluse le coppie entrambe dello storico importato dal tuo Excel (lì le spese uguali vicine
    sono reali, es. due caffè) e quelle arrivate nella stessa importazione (un estratto elenca operazioni
    distinte, es. tre PAC da 200 € lo stesso giorno) e quelle ritrovate entrambe negli estratti."""
    return db.leggi_df(f"""
        SELECT a.id AS id_a, a.data AS data_a, a.descrizione AS desc_a, ma.nome AS metodo_a, a.origine AS origine_a,
               b.id AS id_b, b.data AS data_b, b.descrizione AS desc_b, mb.nome AS metodo_b, b.origine AS origine_b,
               a.importo
        FROM pat_movimenti a
        JOIN pat_movimenti b ON b.id > a.id AND abs(a.importo - b.importo) < 0.01
             AND abs(julianday(a.data) - julianday(b.data)) <= {GIORNI_DOPPIONE}
        JOIN pat_categorie ca ON ca.id = a.categoria_id
        JOIN pat_categorie cb ON cb.id = b.categoria_id AND ca.tipo = cb.tipo
        LEFT JOIN pat_metodi ma ON ma.id = a.metodo_id
        LEFT JOIN pat_metodi mb ON mb.id = b.metodo_id
        WHERE NOT (a.origine = 'import' AND b.origine = 'import')
          -- entrambi ritrovati negli estratti delle banche (ognuno con il suo addebito): sono due spese vere
          AND NOT (a.banca IS NOT NULL AND b.banca IS NOT NULL)
          AND NOT (a.origine = b.origine AND a.origine != 'manuale'
                   AND substr(a.creato, 1, 16) = substr(b.creato, 1, 16))
        ORDER BY a.data DESC""")


DOPO = "— Decido dopo"


def _sezione_doppioni() -> None:
    coppie = doppioni_esistenti()
    if not coppie.empty:
        confermate = {(r["id_a"], r["id_b"]) for r in db.leggi("SELECT id_a, id_b FROM pat_non_doppioni")}
        coppie = coppie[[(a, b) not in confermate for a, b in zip(coppie["id_a"], coppie["id_b"])]]
    if coppie.empty:
        return
    ELIMINA, OK = "🗑️ Elimina il secondo", "✅ Non è un doppione"
    with st.expander(f"⚠️ Possibili doppioni ({len(coppie)})", expanded=True):
        st.caption("Coppie con lo stesso importo e data entro 3 giorni, registrate in momenti diversi (es. una dal "
                   "tuo storico e una da un estratto). Per ognuna scegli cosa fare: **elimina il secondo** se è un "
                   "doppione, oppure **non è un doppione** se sono due spese vere (la coppia non verrà più proposta).")
        vista = pd.DataFrame({
            "azione": DOPO,
            "importo": coppie["importo"],
            "primo": coppie.apply(lambda r: f"{pd.to_datetime(r['data_a']):%d/%m/%Y} {r['desc_a']} "
                                            f"({r['metodo_a'] or '-'}, {r['origine_a']})", axis=1),
            "secondo": coppie.apply(lambda r: f"{pd.to_datetime(r['data_b']):%d/%m/%Y} {r['desc_b']} "
                                              f"({r['metodo_b'] or '-'}, {r['origine_b']})", axis=1),
            "id_a": coppie["id_a"], "id_b": coppie["id_b"]})
        ed = st.data_editor(vista, hide_index=True, width="stretch", key="pv_doppi",
                            disabled=["importo", "primo", "secondo"],
                            column_config={"azione": st.column_config.SelectboxColumn(
                                               "Azione", options=[DOPO, ELIMINA, OK], required=True, width="medium"),
                                           "importo": st.column_config.NumberColumn("Importo €", format="localized",
                                                                                    step=0.01),
                                           "id_a": None, "id_b": None})
        da_eliminare = ed[ed["azione"] == ELIMINA]["id_b"].tolist()
        da_confermare = ed[ed["azione"] == OK][["id_a", "id_b"]].values.tolist()
        n = len(da_eliminare) + len(da_confermare)
        if st.button(f"Applica ({len(da_eliminare)} da eliminare, {len(da_confermare)} confermate)", disabled=not n,
                     type="primary"):
            if da_eliminare:
                db.backup(f"prima_doppioni_{datetime.now():%Y%m%d_%H%M}.db")
            with db.connessione() as conn:
                conn.executemany("DELETE FROM pat_movimenti WHERE id=?", [(int(i),) for i in set(da_eliminare)])
                conn.executemany("INSERT OR IGNORE INTO pat_non_doppioni (id_a, id_b) VALUES (?,?)",
                                 [(int(a), int(b)) for a, b in da_confermare])
            _flash(f"Eliminati {len(set(da_eliminare))} doppioni, {len(da_confermare)} coppie confermate.", "✅")
            st.rerun()


def _riquadro_verifica(sospetti: pd.DataFrame, titolo: str, spiegazione: str, controllo: str,
                       categoria: str, icona: str, chiave: str) -> None:
    """Elenco di movimenti forse da spostare in `categoria`: per ognuno scegli se spostarlo o confermare che
    la categoria attuale è giusta (in quel caso non viene più proposto)."""
    sospetti = sospetti[~sospetti["confermato"].fillna("").str.contains(controllo)]
    if sospetti.empty:
        return
    SPOSTA, OK = f"{icona} Sposta in {categoria}", "✅ È corretta così"
    with st.expander(f"{titolo} ({len(sospetti)} · {_euro(sospetti['importo'].sum())})", expanded=True):
        st.caption(spiegazione + " Nella prima colonna **Azione** scegli per ogni riga: **Sposta**, oppure **È "
                                 "corretta così** (il movimento non verrà più proposto), oppure lascia **Decido dopo**. "
                                 "Poi clicca **Applica**.")
        vista = sospetti[["id", "data", "descrizione", "importo", "categoria", "metodo"]].copy()
        vista.insert(0, "azione", DOPO)
        ed = st.data_editor(vista, hide_index=True, width="stretch", key=chiave,
                            disabled=["data", "descrizione", "importo", "categoria", "metodo"],
                            column_config={"azione": st.column_config.SelectboxColumn(
                                               "👉 Azione (scegli)", options=[DOPO, SPOSTA, OK], required=True,
                                               width="medium"),
                                           "id": None,
                                           "data": st.column_config.DateColumn("Data", format="DD/MM/YYYY"),
                                           "descrizione": st.column_config.TextColumn("Descrizione", width="large"),
                                           "importo": st.column_config.NumberColumn("Importo €", format="localized",
                                                                                    step=0.01)})
        sposta = ed[ed["azione"] == SPOSTA]["id"].tolist()
        conferma = ed[ed["azione"] == OK]["id"].tolist()
        if st.button(f"Applica ({len(sposta)} da spostare, {len(conferma)} confermati)", type="primary",
                     disabled=not (sposta or conferma), key=f"{chiave}_ok"):
            cid = _ids("pat_categorie")[categoria]
            with db.connessione() as conn:
                conn.executemany("UPDATE pat_movimenti SET categoria_id=? WHERE id=?", [(cid, int(i)) for i in sposta])
                conn.executemany("UPDATE pat_movimenti SET confermato = trim(coalesce(confermato,'') || ' ' || ?) "
                                 "WHERE id=?", [(controllo, int(i)) for i in conferma])
            _flash(f"{len(sposta)} spostati in {categoria}, {len(conferma)} confermati.", icona)
            st.rerun()


def _sezione_investimenti_come_spese(df: pd.DataFrame) -> None:
    """Spese che in realtà sono investimenti (fondi, PAC, azioni, obbligazioni…)."""
    _riquadro_verifica(df[(df["tipo"] == "Spesa corrente") & df["descrizione"].map(regole.e_investimento)],
                       "📈 Investimenti registrati come spese",
                       "Alimentazione di fondi, PAC, acquisto di azioni o obbligazioni non sono spese: spostali in "
                       "**Investimenti**, così non pesano su spese correnti e risparmio.",
                       "inv", "Investimenti", "📈", "pv_inv")


def _sezione_disinvestimenti_come_entrate(df: pd.DataFrame) -> None:
    """Entrate che sono vendite o rimborsi di investimenti (capitale che rientra, non reddito)."""
    _riquadro_verifica(df[(df["tipo"] == "Entrata") & df["descrizione"].map(regole.e_disinvestimento)],
                       "🔄 Vendite di investimenti registrate come entrate",
                       "Vendite di titoli, rimborsi di fondi o obbligazioni a scadenza sono **capitale che rientra**, "
                       "non reddito: spostali in **Disinvestimenti**, così non gonfiano entrate e risparmio.",
                       "disinv", "Disinvestimenti", "🔄", "pv_disinv")


def sezione_movimenti(df: pd.DataFrame) -> None:
    if df.empty:
        st.info("Nessun movimento.")
        return
    _sezione_investimenti_come_spese(df)
    _sezione_disinvestimenti_come_entrate(df)
    _sezione_doppioni()
    anni = sorted(df["anno"].dropna().astype(int).unique(), reverse=True)
    with st.expander("🔎 Ricerca e filtri", expanded=True):
        c = st.columns([1, 1, 2])
        anno = c[0].selectbox("Anno", ["Tutti"] + anni, key="pv_anno")
        mese = c[1].selectbox("Mese", ["Tutti"] + MESI, key="pv_mese")
        testo = c[2].text_input("Cerca nella descrizione", key="pv_testo")
        c = st.columns(3)
        f_tipi = c[0].multiselect("Tipo", TIPI, key="pv_tipi", placeholder="Tutti")
        f_cat = c[1].multiselect("Categoria", [x["nome"] for x in _categorie(False)], key="pv_cat", placeholder="Tutte")
        f_met = c[2].multiselect("Metodo", [x["nome"] for x in _metodi(False)], key="pv_met", placeholder="Tutti")
    vista = df
    if anno != "Tutti":
        vista = vista[vista["anno"] == anno]
    if mese != "Tutti":
        vista = vista[vista["mese"] == MESI.index(mese) + 1]
    if testo:
        vista = vista[vista["descrizione"].str.contains(testo, case=False, na=False, regex=False)]
    if f_tipi:
        vista = vista[vista["tipo"].isin(f_tipi)]
    if f_cat:
        vista = vista[vista["categoria"].isin(f_cat)]
    if f_met:
        vista = vista[vista["metodo"].isin(f_met)]

    usc = vista[vista["tipo"] != "Entrata"]["importo"].sum()
    ent = vista[vista["tipo"] == "Entrata"]["importo"].sum()
    st.markdown(f"**{len(vista)}** movimenti · uscite **{_euro(usc)}**"
                + (f" · entrate **{_euro(ent)}**" if ent else ""))
    if len(vista) > 2000:
        st.caption("Ne mostro i 2.000 più recenti: usa i filtri per restringere.")
        vista = vista.head(2000)

    tabella = vista[["id", "data", "descrizione", "importo", "categoria", "metodo", "note"]].copy()
    tabella["note"] = tabella["note"].fillna("")
    tabella.insert(0, "elimina", False)
    modificata = st.data_editor(
        tabella, hide_index=True, width="stretch", key=f"pv_editor_{st.session_state.get('pv_ver', 0)}",
        disabled=["id"],
        column_config={
            "elimina": st.column_config.CheckboxColumn("🗑️", width="small"),
            "id": None,
            "data": st.column_config.DateColumn("Data", format="DD/MM/YYYY"),
            "descrizione": st.column_config.TextColumn("Descrizione", width="large"),
            "importo": st.column_config.NumberColumn("Importo €", format="localized", step=0.01,
                                                     help="Negativo = rettifica che riduce la categoria (es. sconto "
                                                          "sul canone, rimborso FASI, ritenuta su un dividendo)"),
            "categoria": st.column_config.SelectboxColumn("Categoria",
                                                          options=[x["nome"] for x in _categorie(False)]),
            "metodo": st.column_config.SelectboxColumn("Metodo", options=[x["nome"] for x in _metodi(False)]),
            "note": st.column_config.TextColumn("Note"),
        })
    stato = st.session_state.get(f"pv_editor_{st.session_state.get('pv_ver', 0)}", {})
    cambiate = stato.get("edited_rows", {})
    da_eliminare = modificata[modificata["elimina"]]["id"].tolist()
    if cambiate:
        c1, c2 = st.columns([1, 4])
        if c1.button("💾 Salva modifiche", type="primary"):
            cid, mid = _ids("pat_categorie"), _ids("pat_metodi")
            tipi = _mappa_tipi()
            with db.connessione() as conn:
                for pos, modifiche in cambiate.items():
                    r = modificata.iloc[int(pos)]
                    if r["elimina"]:
                        continue
                    importo = float(r["importo"] or 0)
                    # un'entrata spostata in una categoria di spesa (es. rimborso degli amici → Viaggi) deve
                    # ridurre quella spesa, e viceversa: se cambia solo la categoria, l'importo cambia segno
                    vecchia = tabella.iloc[int(pos)]["categoria"]
                    if "categoria" in modifiche and "importo" not in modifiche \
                            and segno_categoria(vecchia, tipi) != segno_categoria(r["categoria"], tipi):
                        importo = -importo
                    conn.execute("""UPDATE pat_movimenti SET data=?, descrizione=?, importo=?, categoria_id=?,
                                    metodo_id=?, note=? WHERE id=?""",
                                 (pd.to_datetime(r["data"]).date().isoformat(), str(r["descrizione"]).upper(),
                                  importo, cid.get(r["categoria"]), mid.get(r["metodo"]),
                                  (r["note"] or None) if isinstance(r["note"], str) else None, int(r["id"])))
                for i in da_eliminare:
                    conn.execute("DELETE FROM pat_movimenti WHERE id=?", (int(i),))
            _flash("Modifiche salvate.")
            st.session_state["pv_ver"] = st.session_state.get("pv_ver", 0) + 1
            st.rerun()
        c2.caption(f"{len(cambiate)} righe modificate"
                   + (f", {len(da_eliminare)} da eliminare" if da_eliminare else ""))


# ==========================================================================
# Sezione: riepilogo per mese / anno
# ==========================================================================
def _tabella_mesi(df: pd.DataFrame, anno: int) -> pd.DataFrame:
    d = df[df["anno"] == anno]
    righe = []
    for m in range(1, 13):
        x = d[d["mese"] == m]
        if x.empty and (anno, m) > (date.today().year, date.today().month):
            continue
        tot = {t: x[x["tipo"] == t]["importo"].sum() for t in TIPI}
        righe.append({"Mese": MESI[m - 1], "Spese correnti": tot["Spesa corrente"], "Tasse e addebiti": tot["Tasse"],
                      "Assicurazioni": tot["Assicurazione"], "Investimenti netti": investimento_netto(x),
                      "Entrate": tot["Entrata"],
                      "Risparmio": tot["Entrata"] - tot["Spesa corrente"] - tot["Tasse"]})
    t = pd.DataFrame(righe)
    if not t.empty:
        somma = t.drop(columns="Mese").sum()
        t.loc[len(t)] = {"Mese": "TOTALE", **somma.to_dict()}
    return t


def sezione_riepilogo(df: pd.DataFrame) -> None:
    if df.empty:
        st.info("Nessun movimento.")
        return
    anni = sorted(df["anno"].dropna().astype(int).unique(), reverse=True)
    c1, c2 = st.columns([1, 3])
    anno = c1.selectbox("Anno", anni, key="pr_anno")
    t = _tabella_mesi(df, anno)
    if not (df[(df["anno"] == anno) & (df["tipo"] == "Entrata")]["importo"].sum()):
        t = t.drop(columns=["Entrate", "Risparmio"])
    for k in ("Assicurazioni", "Investimenti netti"):
        if k in t and not t[k].abs().sum():
            t = t.drop(columns=[k])
    st.dataframe(t.style.format({k: _euro for k in t.columns if k != "Mese"})
                 .apply(lambda r: ["font-weight:700" if r["Mese"] == "TOTALE" else "" for _ in r], axis=1),
                 hide_index=True, width="stretch", height=38 + 35 * len(t))

    d = df[(df["anno"] == anno) & df["tipo"].isin(["Spesa corrente", "Tasse"])]
    if d.empty:
        return
    st.markdown("##### Spese per categoria")
    mesi_opz = ["Tutto l'anno"] + [MESI[m - 1] for m in sorted(d["mese"].unique())]
    periodo = st.segmented_control("Periodo", mesi_opz, default="Tutto l'anno", key=f"pr_periodo_{anno}",
                                   label_visibility="collapsed") or "Tutto l'anno"
    if periodo != "Tutto l'anno":
        d = d[d["mese"] == MESI.index(periodo) + 1]
    per_cat = d.groupby("categoria", dropna=False)["importo"].sum().sort_values(ascending=False).reset_index()
    per_cat["categoria"] = per_cat["categoria"].fillna("(senza categoria)")
    grafico = alt.Chart(per_cat).mark_bar(color="#1b2440", cornerRadiusEnd=3).encode(
        x=alt.X("importo:Q", title="€"), y=alt.Y("categoria:N", sort="-x", title=None),
        tooltip=[alt.Tooltip("categoria:N", title="Categoria"), alt.Tooltip("importo:Q", title="€", format=",.2f")])
    c1, c2 = st.columns([3, 2])
    c1.altair_chart(grafico.properties(height=max(200, 26 * len(per_cat))), width="stretch")
    per_met = d.groupby("metodo", dropna=False)["importo"].sum().sort_values(ascending=False).reset_index()
    per_met.columns = ["Metodo di pagamento", "Totale"]
    per_met["Totale"] = per_met["Totale"].map(_euro)
    c2.dataframe(per_met, hide_index=True, width="stretch")
    per_cat.columns = ["Categoria", "Totale"]
    per_cat["Quota"] = (per_cat["Totale"] / per_cat["Totale"].sum()).map(lambda x: f"{x:.1%}".replace(".", ","))
    per_cat["Totale"] = per_cat["Totale"].map(_euro)
    c2.dataframe(per_cat, hide_index=True, width="stretch")


def spese_annue(df: pd.DataFrame) -> pd.DataFrame:
    """Come il foglio 'SPESE ANNUE', con due medie: solo spese correnti, e con tasse e addebiti."""
    oggi = date.today()
    d = df[df["tipo"].isin(["Spesa corrente", "Tasse"])]
    righe = []
    for anno in sorted(d["anno"].dropna().astype(int).unique(), reverse=True):
        x = d[d["anno"] == anno]
        mesi = 12
        if anno == oggi.year:
            # anno in corso: solo i mesi completi (il mese corrente è parziale)
            mesi = oggi.month - 1
            if mesi == 0:
                continue
            x = x[x["mese"] <= mesi]
        righe.append({"Anno": anno, "Spese correnti": x[x["tipo"] == "Spesa corrente"]["importo"].sum(),
                      "Tasse e addebiti": x[x["tipo"] == "Tasse"]["importo"].sum(), "Totale": x["importo"].sum(),
                      "Mesi": mesi})
    t = pd.DataFrame(righe)
    if t.empty:
        return t
    t["Media correnti"] = t["Spese correnti"] / t["Mesi"]
    t["% correnti"] = t["Media correnti"] / t["Media correnti"].shift(-1) - 1
    t["Media totale"] = t["Totale"] / t["Mesi"]
    t["% totale"] = t["Media totale"] / t["Media totale"].shift(-1) - 1
    return t


def sezione_annue(df: pd.DataFrame) -> None:
    t = spese_annue(df)
    if t.empty:
        st.info("Nessuna spesa.")
        return
    oggi = date.today()
    mc = oggi.month - 1
    st.caption("Due medie mensili: **solo spese correnti**, e **con tasse e addebiti** (F24, bolli, canoni e "
               "commissioni bancarie). Investimenti, giroconti ed entrate sono esclusi. "
               + (f"Per il {oggi.year} conto solo i {mc} mesi completi (gennaio–{MESI[mc - 1].lower()}): il mese "
                  "in corso è escluso; le variazioni confrontano le medie mensili." if mc else ""))
    vista = t.copy()
    vista["Anno"] = vista.apply(lambda r: f"{int(r['Anno'])} (gen–{MESI[int(r['Mesi']) - 1][:3].lower()})"
                                if r["Mesi"] != 12 else str(int(r["Anno"])),
                                axis=1)
    vista = vista.drop(columns="Mesi")
    vista = vista[["Anno", "Spese correnti", "Media correnti", "% correnti", "Tasse e addebiti", "Totale",
                   "Media totale", "% totale"]]
    for k in ("% correnti", "% totale"):
        vista[k] = vista[k].map(lambda v: "" if v is None or pd.isna(v) else f"{v:+.1%}".replace(".", ","))

    def colore(v):
        if not v:
            return ""
        return "color:#c62828" if v.startswith("+") else "color:#2e7d32"

    euro = {k: _euro for k in ("Spese correnti", "Media correnti", "Tasse e addebiti", "Totale", "Media totale")}
    st.dataframe(vista.style.format(euro).map(colore, subset=["% correnti", "% totale"])
                 .set_properties(subset=["Media correnti", "Media totale"], **{"font-weight": "600"}),
                 hide_index=True, width="stretch", height=min(40 + 35 * len(vista), 700),
                 column_config={"Anno": st.column_config.TextColumn("Anno", width=120)})
    lungo = t.melt(id_vars="Anno", value_vars=["Media correnti", "Media totale"], var_name="Media",
                   value_name="Euro")
    lungo["Media"] = lungo["Media"].map({"Media correnti": "Solo spese correnti",
                                         "Media totale": "Con tasse e addebiti"})
    grafico = alt.Chart(lungo).mark_bar(cornerRadiusEnd=3).encode(
        x=alt.X("Anno:O", title=None),
        xOffset=alt.XOffset("Media:N", sort=["Solo spese correnti", "Con tasse e addebiti"]),
        y=alt.Y("Euro:Q", title="Media mensile €"),
        color=alt.Color("Media:N", title=None, sort=["Solo spese correnti", "Con tasse e addebiti"],
                        scale=alt.Scale(range=["#7B1E3A", "#D9A5B3"]), legend=alt.Legend(orient="top")),
        tooltip=[alt.Tooltip("Anno:O"), alt.Tooltip("Media:N"), alt.Tooltip("Euro:Q", format=",.0f")])
    st.altair_chart(grafico.properties(height=280), width="stretch")


# ==========================================================================
# Sezione: spese dell'anno mese per mese
# ==========================================================================
def spese_mesi(df: pd.DataFrame, anno: int) -> pd.DataFrame:
    """Come Spese annue, ma con i mesi di un anno; ogni mese confrontato con lo stesso mese dell'anno prima."""
    oggi = date.today()
    d = df[df["tipo"].isin(["Spesa corrente", "Tasse"])]
    righe = []
    ultimo = oggi.month if anno == oggi.year else 12
    for m in range(1, ultimo + 1):
        x = d[(d["anno"] == anno) & (d["mese"] == m)]
        p = d[(d["anno"] == anno - 1) & (d["mese"] == m)]
        corr, corr_p = x[x["tipo"] == "Spesa corrente"]["importo"].sum(), p[p["tipo"] == "Spesa corrente"]["importo"].sum()
        tot, tot_p = x["importo"].sum(), p["importo"].sum()
        righe.append({"Mese": MESI[m - 1] + (" (in corso)" if (anno, m) == (oggi.year, oggi.month) else ""),
                      "n": m, "Spese correnti": corr,
                      "% correnti": corr / corr_p - 1 if corr_p else None,
                      "Tasse e addebiti": x[x["tipo"] == "Tasse"]["importo"].sum(), "Totale": tot,
                      "% totale": tot / tot_p - 1 if tot_p else None})
    return pd.DataFrame(righe)


def sezione_mesi_anno(df: pd.DataFrame) -> None:
    oggi = date.today()
    anni = sorted({int(a) for a in df[df["tipo"].isin(["Spesa corrente", "Tasse"])]["anno"].dropna()}
                  | {oggi.year}, reverse=True)
    c1, _ = st.columns([1, 3])
    anno = c1.selectbox("Anno", anni, key="pma_anno")
    t = spese_mesi(df, anno)
    completi = t[~t["Mese"].str.contains("in corso")]
    st.caption(f"Ogni mese è confrontato con lo stesso mese del {anno - 1}. Due misure: **solo spese correnti**, "
               "e **con tasse e addebiti** (F24, bolli, canoni e commissioni bancarie)."
               + (" Il mese in corso è parziale e non entra nella media." if anno == oggi.year else ""))
    if len(completi):
        c = st.columns(4)
        c[0].metric("🧾 Spese correnti", _euro0(t["Spese correnti"].sum()))
        c[1].metric("📊 Media mensile correnti", _euro0(completi["Spese correnti"].mean()),
                    help=f"Media dei {len(completi)} mesi completi")
        c[2].metric("Σ Con tasse e addebiti", _euro0(t["Totale"].sum()))
        c[3].metric("📊 Media mensile totale", _euro0(completi["Totale"].mean()),
                    help=f"Media dei {len(completi)} mesi completi")
    vista = t.drop(columns="n").copy()
    somma = {"Mese": "TOTALE", "Spese correnti": t["Spese correnti"].sum(), "% correnti": None,
             "Tasse e addebiti": t["Tasse e addebiti"].sum(), "Totale": t["Totale"].sum(), "% totale": None}
    media = {"Mese": f"MEDIA ({len(completi)} mesi)", "Spese correnti": completi["Spese correnti"].mean(),
             "% correnti": None, "Tasse e addebiti": completi["Tasse e addebiti"].mean(),
             "Totale": completi["Totale"].mean(), "% totale": None}
    vista = pd.concat([vista, pd.DataFrame([somma, media])], ignore_index=True)
    vista = vista[["Mese", "Spese correnti", "% correnti", "Tasse e addebiti", "Totale", "% totale"]]
    for k in ("% correnti", "% totale"):
        vista[k] = vista[k].map(lambda v: "" if v is None or pd.isna(v) else f"{v:+.1%}".replace(".", ","))

    def colore(v):
        if not v:
            return ""
        return "color:#c62828" if v.startswith("+") else "color:#2e7d32"

    st.dataframe(vista.style.format({k: _euro for k in ("Spese correnti", "Tasse e addebiti", "Totale")})
                 .map(colore, subset=["% correnti", "% totale"])
                 .apply(lambda r: ["font-weight:700" if r["Mese"] in ("TOTALE",) or r["Mese"].startswith("MEDIA")
                                   else "" for _ in r], axis=1),
                 hide_index=True, width="stretch", height=38 + 35 * len(vista),
                 column_config={"Mese": st.column_config.TextColumn("Mese", width=150)})
    lungo = t.melt(id_vars=["Mese", "n"], value_vars=["Spese correnti", "Totale"], var_name="Misura",
                   value_name="Euro")
    lungo["Misura"] = lungo["Misura"].map({"Spese correnti": "Solo spese correnti", "Totale": "Con tasse e addebiti"})
    lungo["Mese breve"] = lungo["n"].map(lambda m: MESI[m - 1][:3])
    ordine = [MESI[m - 1][:3] for m in t["n"]]
    grafico = alt.Chart(lungo).mark_bar(cornerRadiusEnd=3).encode(
        x=alt.X("Mese breve:N", sort=ordine, title=None, axis=alt.Axis(labelAngle=0)),
        xOffset=alt.XOffset("Misura:N", sort=["Solo spese correnti", "Con tasse e addebiti"]),
        y=alt.Y("Euro:Q", title="€"),
        color=alt.Color("Misura:N", title=None, sort=["Solo spese correnti", "Con tasse e addebiti"],
                        scale=alt.Scale(range=["#7B1E3A", "#D9A5B3"]), legend=alt.Legend(orient="top")),
        tooltip=[alt.Tooltip("Mese:N"), alt.Tooltip("Misura:N"), alt.Tooltip("Euro:Q", format=",.0f")])
    st.altair_chart(grafico.properties(height=280), width="stretch")


# ==========================================================================
# Sezione: investimenti e assicurazioni
# ==========================================================================
_PREFISSI_GENERICI = re.compile(r"^(ADDEBITO RATA ASSICURAZIONE|ACQUISTO/SOTTOSCRIZIONE|SOTTOSCRIZIONE|RIMBORSO/VENDITA|"
                                r"COMPRAVENDITA TITOLI|BONIFICO)\s+-\s+")
_RUMORE = [re.compile(p) for p in (r"\bDEC\b.*$", r"\b\d{2}[./]\d{2}[./]\d{2,4}\b", r"\bSOTT\.\s*", r"\bRIMB\.\s*",
                                   r"\s+-\s*$", r"\s+IT$", r"\bMOGLIANO VENE\b", r"\bOP\.\s*%\S+.*$")]
_NOTA_PRODOTTO = re.compile(r"^Prodotto:\s*([^·]+)")


def prodotto(descrizione: str, note: str | None) -> str:
    """Nome del prodotto per investimenti e polizze: dalla nota 'Prodotto: …' (es. dalle ricevute delle
    polizze) se c'è, altrimenti dalla descrizione ripulita da date e prefissi generici."""
    if isinstance(note, str) and (m := _NOTA_PRODOTTO.search(note)):
        return m.group(1).strip()
    t = _PREFISSI_GENERICI.sub("", (descrizione or "").upper())
    for r in _RUMORE:
        t = r.sub(" ", t)
    t = re.sub(r"\b(UCI LIF|ULI) RATA\b", "P-PLAN (UCI LIFE) RATA", t)
    return re.sub(r"\s{2,}", " ", t).strip(" -") or (descrizione or "")


def sezione_inv_ass(df: pd.DataFrame) -> None:
    d = df[df["tipo"].isin(["Investimento", "Assicurazione"]) | (df["categoria"] == "Disinvestimenti")].copy()
    if d.empty:
        st.info("Nessun investimento o premio assicurativo registrato.")
        return
    oggi = date.today()
    anni = sorted({int(a) for a in d["anno"].dropna()} | {oggi.year}, reverse=True)
    c1, c2 = st.columns([1, 3])
    anno = c1.selectbox("Anno", anni, key="pia_anno")
    d = d[d["anno"] == anno]
    mesi_presenti = sorted(int(m) for m in d["mese"].dropna().unique())
    periodo = c2.segmented_control("Periodo", ["Tutto l'anno"] + [MESI[m - 1][:3] for m in mesi_presenti],
                                   default="Tutto l'anno", key=f"pia_per_{anno}",
                                   label_visibility="collapsed") or "Tutto l'anno"
    if periodo != "Tutto l'anno":
        d = d[d["mese"] == [MESI[m - 1][:3] for m in range(1, 13)].index(periodo) + 1]
    if d.empty:
        st.info("Nessun movimento nel periodo.")
        return
    d["prodotto"] = [prodotto(a, b) for a, b in zip(d["descrizione"], d["note"])]
    d["istituto"] = [istituto_di(m, x) for m, x in zip(d["metodo"], d["descrizione"])]
    disinv_mask = d["categoria"] == "Disinvestimenti"
    d["valore"] = d["importo"].where(~disinv_mask, -d["importo"])   # i disinvestimenti riducono l'investito
    investito = d[d["tipo"] == "Investimento"]["importo"].sum()
    disinvestito = d[disinv_mask]["importo"].sum()
    vita = d[d["categoria"] == regole.CAT_POLIZZE_VITA]["importo"].sum()
    prot = d[(d["tipo"] == "Assicurazione") & (d["categoria"] != regole.CAT_POLIZZE_VITA)]["importo"].sum()

    st.markdown("##### 📈 Investimenti")
    c = st.columns(3)
    c[0].metric("Investito", _euro0(investito), help="Sottoscrizioni di fondi, SICAV, ETF, titoli, PAC")
    c[1].metric("Disinvestito", _euro0(disinvestito), help="Vendite e rimborsi di titoli e fondi (capitale rientrato). "
                "Cedole, dividendi e interessi sono rendite finanziarie, cioè entrate, e qui non contano.")
    c[2].metric("Investimento netto", _euro0(investito - disinvestito), help="Investito − disinvestito")
    per_ist = d[(d["tipo"] == "Investimento") | disinv_mask].assign(
        inv=lambda x: x["importo"].where(x["tipo"] == "Investimento", 0.0),
        dis=lambda x: x["importo"].where(x["categoria"] == "Disinvestimenti", 0.0)).groupby("istituto")[["inv", "dis"]].sum()
    if len(per_ist):
        per_ist["netto"] = per_ist["inv"] - per_ist["dis"]
        per_ist = per_ist.sort_values("inv", ascending=False)
        per_ist.loc["TOTALE"] = per_ist.sum()
        tab_ist = per_ist.reset_index().rename(columns={"istituto": "Banca / istituto", "inv": "Investito",
                                                        "dis": "Disinvestito", "netto": "Investimento netto"})
        st.dataframe(tab_ist.style.format({k: _euro for k in ("Investito", "Disinvestito", "Investimento netto")})
                     .set_properties(subset=["Investito", "Disinvestito", "Investimento netto"],
                                     **{"text-align": "right"})
                     .apply(lambda r: ["font-weight:700" if r.iloc[0] == "TOTALE" else "" for _ in r], axis=1),
                     hide_index=True, width="content",
                     column_config={"Banca / istituto": st.column_config.TextColumn(width=180),
                                    **{k: st.column_config.TextColumn(width=150)
                                       for k in ("Investito", "Disinvestito", "Investimento netto")}})
    st.markdown("##### 🛡️ Assicurazioni")
    c = st.columns(3)
    c[0].metric("☂️ Polizze vita e previdenza", _euro0(vita), help="Premi di polizze vita/risparmio e PIP")
    c[1].metric("🛡️ Assicurazioni protezione", _euro0(prot), help="LTC, viaggio, sport, auto, casa…")
    c[2].metric("Σ Totale premi", _euro0(vita + prot))

    st.markdown("##### Per prodotto")
    st.caption("I disinvestimenti compaiono con il segno meno.")
    mesi_col = [MESI[m - 1][:3] for m in sorted(int(m) for m in d["mese"].unique())]
    d["mese_breve"] = d["mese"].map(lambda m: MESI[int(m) - 1][:3])
    piv = d.pivot_table(index=["categoria", "prodotto"], columns="mese_breve", values="valore", aggfunc="sum")
    piv = piv.reindex(columns=mesi_col)
    piv["Totale"] = piv.sum(axis=1)
    piv["N."] = d.groupby(["categoria", "prodotto"]).size()
    ordine_cat = {"Investimenti": 0, "Disinvestimenti": 1, regole.CAT_POLIZZE_VITA: 2, "Assicurazioni": 3}
    piv = piv.reset_index()
    piv["_o"] = piv["categoria"].map(lambda c: ordine_cat.get(c, 9))
    piv["_a"] = piv["Totale"].abs()
    piv = piv.sort_values(["_o", "_a"], ascending=[True, False]).drop(columns=["_o", "_a"])
    piv = piv.rename(columns={"categoria": "Categoria", "prodotto": "Prodotto"})
    piv = piv[["Categoria", "Prodotto", "N.", "Totale"] + mesi_col]
    for k in ["Totale"] + mesi_col:
        piv[k] = piv[k].map(lambda v: "" if pd.isna(v) else _euro(v))
    st.dataframe(piv.style.set_properties(subset=["Totale"], **{"font-weight": "600"})
                 .set_properties(subset=["Totale"] + mesi_col, **{"text-align": "right"}),
                 hide_index=True, width="stretch", height=min(38 + 35 * len(piv), 600),
                 column_config={"Prodotto": st.column_config.TextColumn("Prodotto", width=300),
                                "Categoria": st.column_config.TextColumn("Categoria", width=170),
                                "N.": st.column_config.NumberColumn("N.", width=45),
                                "Totale": st.column_config.TextColumn("Totale", width=115),
                                **{k: st.column_config.TextColumn(k, width=105) for k in mesi_col}})

    with st.expander(f"📋 Tutti i movimenti ({len(d)})"):
        tab = d.sort_values("data", ascending=False)[["data", "descrizione", "prodotto", "valore", "categoria",
                                                       "istituto", "note"]].copy().rename(columns={"valore": "importo"})
        tab["note"] = tab["note"].fillna("")
        st.dataframe(tab, hide_index=True, width="stretch",
                     column_config={"data": st.column_config.DateColumn("Data", format="DD/MM/YYYY"),
                                    "descrizione": st.column_config.TextColumn("Descrizione", width="large"),
                                    "prodotto": "Prodotto",
                                    "importo": st.column_config.NumberColumn("Importo €", format="localized",
                                                                             step=0.01),
                                    "categoria": "Categoria", "istituto": "Istituto", "note": "Note"})
    st.caption("Il prodotto viene dalla descrizione del movimento. Per dargli un nome preciso scrivi nelle note "
               "**Prodotto: nome** (dalla sezione 📋 Movimenti), oppure carica le ricevute delle polizze in "
               "📥 Importa / Esporta.")


# ==========================================================================
# Sezione: entrate
# ==========================================================================
def _scelta_anno(df: pd.DataFrame, chiave: str, solo_con_entrate: bool = False):
    d = df[df["tipo"] == "Entrata"] if solo_con_entrate else df
    anni = sorted(d["anno"].dropna().astype(int).unique(), reverse=True)
    if not anni:
        return None
    return st.selectbox("Anno", anni, key=chiave)


def sezione_entrate(df: pd.DataFrame) -> None:
    ent = df[df["tipo"] == "Entrata"]
    if ent.empty:
        st.info("Nessuna entrata registrata. Importale dall'export Fineco in 📥 Importa / Esporta, oppure "
                "inseriscile da ➕ Nuovo movimento scegliendo **➕ Entrata**.")
        return
    c1, _ = st.columns([1, 3])
    with c1:
        anno = _scelta_anno(df, "pe_anno", solo_con_entrate=True)
    d = ent[ent["anno"] == anno]
    oggi = date.today()
    mesi = oggi.month if anno == oggi.year else 12
    per_cat = d.groupby("categoria")["importo"].sum().sort_values(ascending=False)
    c = st.columns(2 + min(len(per_cat), 3))
    c[0].metric(f"💰 Entrate {anno}", _euro0(d["importo"].sum()))
    c[1].metric("📊 Media mensile", _euro0(d["importo"].sum() / mesi), help=f"Su {mesi} mesi")
    for i, (cat, val) in enumerate(per_cat.head(3).items()):
        c[2 + i].metric(cat, _euro0(val), f"{val / d['importo'].sum():.0%}".replace(".", ","), delta_color="off")

    rend = d[d["categoria"] == "Rendite finanziarie"]
    ritenute = rend[rend["importo"] < 0]
    if len(ritenute):
        lordo = rend[rend["importo"] > 0]["importo"].sum()
        with st.expander(f"💹 Rendite finanziarie al netto delle tasse: lordo {_euro(lordo)} − ritenute "
                         f"{_euro(-ritenute['importo'].sum())} = netto {_euro(rend['importo'].sum())}"):
            st.caption("Le ritenute su dividendi, cedole e interessi (e le imposte sulle plusvalenze) sono sottratte "
                       "dalle rendite invece di comparire tra le tasse. Qui sotto il dettaglio.")
            dett = rend[["data", "descrizione", "importo"]].sort_values("data", ascending=False).copy()
            dett["tipo"] = dett["importo"].map(lambda x: "Rendita (lorda)" if x > 0 else "Ritenuta / imposta")
            st.dataframe(dett, hide_index=True, width="stretch",
                         column_config={"data": st.column_config.DateColumn("Data", format="DD/MM/YYYY"),
                                        "descrizione": st.column_config.TextColumn("Descrizione", width="large"),
                                        "importo": st.column_config.NumberColumn("Importo €", format="localized",
                                                                                 step=0.01),
                                        "tipo": "Tipo"})

    st.markdown("##### Mese per mese")
    t = d.pivot_table(index="mese", columns="categoria", values="importo", aggfunc="sum").fillna(0)
    t = t[[c for c in per_cat.index if c in t.columns]]
    t["Totale"] = t.sum(axis=1)
    t = t.reindex(range(1, mesi + 1)).fillna(0)
    t.loc[13] = t.sum()
    t.index = [MESI[i - 1] if i <= 12 else "TOTALE" for i in t.index]
    t = t.reset_index().rename(columns={"index": "Mese"})
    st.dataframe(t.style.format({k: _euro for k in t.columns if k != "Mese"})
                 .apply(lambda r: ["font-weight:700" if r["Mese"] == "TOTALE" else "" for _ in r], axis=1),
                 hide_index=True, width="stretch", height=38 + 35 * len(t))

    grafico_d = d.assign(Mese=d["mese"].map(lambda m: f"{m:02d}"))
    grafico = alt.Chart(grafico_d).mark_bar().encode(
        x=alt.X("Mese:O", title=None, axis=alt.Axis(labelExpr="['Gen','Feb','Mar','Apr','Mag','Giu','Lug','Ago',"
                                                      "'Set','Ott','Nov','Dic'][toNumber(datum.value)-1]")),
        y=alt.Y("sum(importo):Q", title="€"),
        color=alt.Color("categoria:N", title=None, legend=alt.Legend(orient="bottom")),
        tooltip=[alt.Tooltip("categoria:N", title="Categoria"),
                 alt.Tooltip("sum(importo):Q", title="€", format=",.2f")])
    st.altair_chart(grafico.properties(height=280), width="stretch")

    stip = d[d["categoria"] == "Stipendio"]
    if not stip.empty:
        st.markdown("##### 💼 Stipendi per azienda")
        stip = stip.assign(Azienda=stip["descrizione"].map(lambda x: esercente(x).replace(" - STIPENDIO", "")))
        per_az = stip.groupby("Azienda")["importo"].agg(["count", "sum"]).sort_values("sum", ascending=False)
        c = st.columns(len(per_az) if len(per_az) <= 4 else 4)
        for i, (az, r) in enumerate(per_az.head(4).iterrows()):
            c[i].metric(az.title(), _euro0(r["sum"]),
                        f"{r['sum'] / per_az['sum'].sum():.0%} · {int(r['count'])} accrediti".replace(".", ","),
                        delta_color="off")
        mesi_az = stip.pivot_table(index="mese", columns="Azienda", values="importo", aggfunc="sum").fillna(0)
        mesi_az = mesi_az[list(per_az.index)].reindex(range(1, mesi + 1)).fillna(0)
        mesi_az.columns = [c.title() for c in mesi_az.columns]
        if len(mesi_az.columns) > 1:
            mesi_az["Totale"] = mesi_az.sum(axis=1)
        mesi_az.loc[13] = mesi_az.sum()
        mesi_az.index = [MESI[i - 1] if i <= 12 else "TOTALE" for i in mesi_az.index]
        mesi_az = mesi_az.reset_index().rename(columns={"index": "Mese"})
        st.dataframe(mesi_az.style.format({k: _euro for k in mesi_az.columns if k != "Mese"})
                     .apply(lambda r: ["font-weight:700" if r["Mese"] == "TOTALE" else "" for _ in r], axis=1),
                     hide_index=True, width="stretch", height=38 + 35 * len(mesi_az))
        st.caption("Gli stipendi in fiorini (K&H) sono convertiti in euro al cambio BCE del giorno dell'accredito. "
                   "Mesi con due accrediti della stessa azienda sono di solito tredicesima o quattordicesima.")

    st.markdown("##### Elenco delle entrate")
    filtro = st.segmented_control("Categoria", ["Tutte"] + list(per_cat.index), default="Tutte",
                                  key=f"pe_cat_{anno}", label_visibility="collapsed") or "Tutte"
    lista = d if filtro == "Tutte" else d[d["categoria"] == filtro]
    vista = lista[["data", "descrizione", "importo", "categoria", "metodo", "note"]].copy()
    vista["data"] = vista["data"].dt.strftime("%d/%m/%Y")
    vista["note"] = vista["note"].fillna("")
    st.markdown(f"**{len(vista)}** entrate · **{_euro(lista['importo'].sum())}**")
    st.dataframe(vista, hide_index=True, width="stretch",
                 column_config={"data": "Data", "descrizione": st.column_config.TextColumn("Descrizione",
                                                                                          width="large"),
                                "importo": st.column_config.NumberColumn("Importo €", format="localized", step=0.01),
                                "categoria": "Categoria", "metodo": "Conto", "note": "Note"})
    st.caption("Per cambiare la categoria di un'entrata usa la sezione 📋 Movimenti (filtro Tipo = Entrata).")


# ==========================================================================
# Sezione: bilancio entrate - uscite
# ==========================================================================
def _bilancio(d: pd.DataFrame, gruppo: str) -> pd.DataFrame:
    righe = []
    for chiave, x in d.groupby(gruppo):
        tot = {t: x[x["tipo"] == t]["importo"].sum() for t in TIPI}
        uscite = tot["Spesa corrente"] + tot["Tasse"]
        risp = tot["Entrata"] - uscite
        righe.append({gruppo: chiave, "Entrate": tot["Entrata"], "Spese correnti": tot["Spesa corrente"],
                      "Tasse e addebiti": tot["Tasse"], "Uscite": uscite, "Risparmio": risp,
                      "% risparmio": risp / tot["Entrata"] if tot["Entrata"] else None,
                      "Assicurazioni": tot["Assicurazione"], "Investito netto": investimento_netto(x),
                      "Resta in liquidità": risp - tot["Assicurazione"] - investimento_netto(x)})
    return pd.DataFrame(righe)


def sezione_bilancio(df: pd.DataFrame) -> None:
    if df.empty:
        st.info("Nessun movimento.")
        return
    st.caption("**Risparmio = entrate − (spese correnti + tasse e addebiti)**. Investimenti e premi assicurativi "
               "(polizze vita, previdenza, coperture) non sono spese correnti: il risparmio che non investi né "
               "versi nelle polizze resta in liquidità. I giroconti tra i tuoi conti non contano.")
    c1, c2 = st.columns([1, 3])
    vista = c1.segmented_control("Vista", ["Per anno", "Per mese"], default="Per anno", key="pb_vista",
                                 label_visibility="collapsed") or "Per anno"
    # un anno entra nel bilancio solo se le entrate sono state registrate davvero (non solo qualche rimborso)
    per_anno = df.groupby(["anno", "tipo"])["importo"].sum().unstack(fill_value=0)
    uscite_anno = per_anno.get("Spesa corrente", 0) + per_anno.get("Tasse", 0)
    entrate_anno = per_anno.get("Entrata", pd.Series(0, index=per_anno.index))
    anni_con_entrate = {int(a) for a in per_anno.index if entrate_anno.get(a, 0) >= 0.25 * max(uscite_anno.get(a, 0), 1)}
    if vista == "Per anno":
        t = _bilancio(df[df["anno"].isin(anni_con_entrate)], "anno").sort_values("anno", ascending=False)
        if t.empty:
            st.info("Il bilancio compare dagli anni in cui hai registrato le entrate.")
            return
        t["anno"] = t["anno"].astype(int).astype(str)
        etichetta = "anno"
        senza = sorted(set(df["anno"].dropna().astype(int)) - anni_con_entrate)
        if senza:
            st.caption(f"Gli anni {senza[0]}–{senza[-1]} non compaiono perché per quegli anni hai registrato "
                       "solo le spese (o poche entrate): importa le entrate per vederne il bilancio.")
    else:
        with c2:
            anni = sorted(anni_con_entrate, reverse=True)
            anno = st.selectbox("Anno", anni, key="pb_anno") if anni else None
        if anno is None:
            st.info("Il bilancio compare dagli anni in cui hai registrato le entrate.")
            return
        t = _bilancio(df[df["anno"] == anno], "mese").sort_values("mese")
        t["mese"] = t["mese"].map(lambda m: MESI[int(m) - 1])
        somma = t.drop(columns=["mese", "% risparmio"]).sum()
        t.loc[len(t)] = {"mese": "TOTALE", **somma.to_dict(),
                         "% risparmio": somma["Risparmio"] / somma["Entrate"] if somma["Entrate"] else None}
        etichetta = "mese"

    principale = t[t[etichetta] != "TOTALE"].iloc[0] if vista == "Per anno" else t.iloc[-1]
    c = st.columns(4)
    nome = principale[etichetta] if vista == "Per anno" else f"{anno}"
    c[0].metric(f"💰 Entrate {nome}", _euro0(principale["Entrate"]))
    c[1].metric(f"🧾 Uscite {nome}", _euro0(principale["Uscite"]), help="Spese correnti + tasse")
    c[2].metric(f"🐷 Risparmio {nome}", _euro0(principale["Risparmio"]),
                f"{principale['% risparmio']:.0%} delle entrate".replace(".", ",")
                if principale["% risparmio"] is not None else None,
                delta_color="normal" if principale["Risparmio"] >= 0 else "inverse")
    c[3].metric(f"📈 Investito netto {nome}", _euro0(principale["Investito netto"]),
                help="Investito − disinvestito")

    tabella = t.rename(columns={etichetta: etichetta.capitalize()})
    col_euro = [k for k in tabella.columns if k not in (etichetta.capitalize(), "% risparmio")]
    tabella["% risparmio"] = tabella["% risparmio"].map(
        lambda v: "" if v is None or pd.isna(v) else f"{v:.0%}".replace(".", ","))

    def colore(v):
        return "color:#c62828" if isinstance(v, (int, float)) and v < 0 else ""

    st.dataframe(tabella.style.format({k: _euro for k in col_euro})
                 .map(colore, subset=["Risparmio", "Resta in liquidità"])
                 .apply(lambda r: ["font-weight:700" if r.iloc[0] == "TOTALE" else "" for _ in r], axis=1),
                 hide_index=True, width="stretch", height=38 + 35 * len(tabella))

    g = t[t[etichetta] != "TOTALE"].copy()
    ordine = list(g[etichetta])
    barre = g.melt(id_vars=[etichetta], value_vars=["Entrate", "Uscite"], var_name="Voce", value_name="Euro")
    base = alt.Chart(barre).mark_bar().encode(
        x=alt.X(f"{etichetta}:N", sort=ordine if vista == "Per mese" else sorted(ordine), title=None),
        xOffset="Voce:N",
        y=alt.Y("Euro:Q", title="€"),
        color=alt.Color("Voce:N", scale=alt.Scale(domain=["Entrate", "Uscite"], range=["#2e7d32", "#7B1E3A"]),
                        legend=alt.Legend(title=None, orient="bottom")),
        tooltip=[alt.Tooltip("Voce:N"), alt.Tooltip("Euro:Q", format=",.2f")])
    linea = alt.Chart(g).mark_line(point=True, color="#c9a227", strokeWidth=3).encode(
        x=alt.X(f"{etichetta}:N", sort=ordine if vista == "Per mese" else sorted(ordine)),
        y=alt.Y("Risparmio:Q"),
        tooltip=[alt.Tooltip("Risparmio:Q", format=",.2f")])
    st.altair_chart((base + linea).properties(height=300), width="stretch")
    st.caption("Barre: entrate (verde) e uscite (bordeaux). Linea dorata: risparmio.")


# ==========================================================================
# Sezione: flussi di liquidità (da dove arriva e dove va il denaro dei conti)
# ==========================================================================
def flussi_anno(df: pd.DataFrame, anno: int) -> list[tuple[str, float]]:
    """Voci che muovono la liquidità nell'anno, con segno (+ entra sui conti, − esce)."""
    x = df[df["anno"] == anno]
    ent = x[x["tipo"] == "Entrata"]
    tot = lambda t: float(x[x["tipo"] == t]["importo"].sum())
    return [("Stipendi", float(ent[ent["categoria"] == "Stipendio"]["importo"].sum())),
            ("Rendite finanziarie", float(ent[ent["categoria"] == "Rendite finanziarie"]["importo"].sum())),
            ("Altre entrate e rimborsi",
             float(ent[~ent["categoria"].isin(["Stipendio", "Rendite finanziarie"])]["importo"].sum())),
            ("Disinvestito", float(x[x["categoria"] == "Disinvestimenti"]["importo"].sum())),
            ("Spese correnti", -tot("Spesa corrente")),
            ("Tasse e addebiti", -tot("Tasse")),
            ("Assicurazioni", -tot("Assicurazione")),
            ("Investito", -tot("Investimento"))]


def sezione_flussi(df: pd.DataFrame) -> None:
    st.caption("Come cambia il **denaro sui conti** nell'anno: si parte dalla liquidità di inizio anno, si "
               "aggiungono le entrate e i disinvestimenti, si tolgono spese, tasse, premi assicurativi e "
               "investimenti. Il risultato è la liquidità che *dovresti* avere; accanto c'è quella *reale* della "
               "sezione 🏦 Patrimonio. L'andamento dei mercati non c'entra: cambia il valore degli investimenti, "
               "non il denaro sui conti.")
    if df.empty:
        st.info("Nessun movimento.")
        return
    anni = sorted({int(a) for a in df[df["tipo"] == "Entrata"]["anno"].dropna()}, reverse=True)
    if not anni:
        st.info("Servono le entrate registrate.")
        return
    oggi = date.today()
    anno = st.selectbox("Anno", anni, key="pfl_anno")
    fine = min(date(anno, 12, 31), oggi)
    inizio_df = patrimonio.liquidita_al(date(anno, 1, 10))
    inizio_df = inizio_df[inizio_df["data"] >= pd.Timestamp(anno - 1, 12, 1)]
    fine_df = patrimonio.liquidita_al(fine)
    fine_df = fine_df[fine_df["data"] > pd.Timestamp(anno, 1, 10)]
    if inizio_df.empty:
        st.warning(f"Manca la liquidità al 31/12/{anno - 1}: caricala in 🏦 Patrimonio → *📜 Importa valori "
                   "passati dal tuo Excel* (o inseriscila a mano con data 31/12).")
        return
    voci = flussi_anno(df, anno)
    liq_inizio = float(inizio_df["liquidita"].sum())
    liq_calcolata = liq_inizio + sum(v for _, v in voci)
    # banche con un conto (liquidità diversa da zero all'inizio o alla fine)
    banche = sorted(set(inizio_df[inizio_df["liquidita"].abs() > 0.5]["istituto"])
                    | set(fine_df[fine_df["liquidita"].abs() > 0.5]["istituto"]))
    mancanti = [b for b in banche if b not in set(fine_df["istituto"])]
    # la liquidità reale è confrontabile solo se ogni banca ha una fotografia nell'anno
    liq_reale = None if mancanti else float(fine_df[fine_df["istituto"].isin(banche)]["liquidita"].sum())

    def delta(v: float) -> str:
        return ("-" if v < 0 else "+") + _euro0(abs(v))

    c = st.columns(4)
    c[0].metric(f"💧 Liquidità al 31/12/{anno - 1}", _euro0(liq_inizio))
    c[1].metric("🧮 Liquidità calcolata", _euro0(liq_calcolata), delta(liq_calcolata - liq_inizio),
                delta_color="normal", help=f"Liquidità iniziale + entrate − uscite fino al {fine:%d/%m/%Y}")
    if liq_reale is not None:
        c[2].metric("🏦 Liquidità reale", _euro0(liq_reale), delta(liq_reale - liq_inizio), delta_color="normal",
                    help="Somma della liquidità nell'ultima fotografia di ogni banca (sezione 🏦 Patrimonio)")
        diff = liq_reale - liq_calcolata
        c[3].metric("❔ Differenza non spiegata", _euro0(diff), delta_color="off",
                    help="Reale − calcolata. Se è grande, mancano movimenti o la fotografia non è aggiornata.")
    else:
        c[2].metric("🏦 Liquidità reale", "—",
                    help="Manca una fotografia di quest'anno per: " + ", ".join(mancanti))
        c[3].caption("Per confrontare la liquidità calcolata con quella reale aggiorna in 🏦 Patrimonio: "
                     + ", ".join(f"**{b}**" for b in mancanti) + ".")

    # grafico a cascata
    righe, cumul = [], liq_inizio
    righe.append({"voce": f"Liquidità 31/12/{anno - 1}", "da": 0, "a": liq_inizio, "tipo": "saldo",
                  "importo": liq_inizio})
    for nome, v in voci:
        if abs(v) < 0.5:
            continue
        righe.append({"voce": nome, "da": cumul, "a": cumul + v, "tipo": "entra" if v > 0 else "esce", "importo": v})
        cumul += v
    righe.append({"voce": "Liquidità calcolata", "da": 0, "a": cumul, "tipo": "saldo", "importo": cumul})
    if liq_reale is not None:
        righe.append({"voce": "Liquidità reale", "da": 0, "a": liq_reale, "tipo": "reale", "importo": liq_reale})
    g = pd.DataFrame(righe)
    ordine = list(g["voce"])
    barre = alt.Chart(g).mark_bar(size=38).encode(
        x=alt.X("voce:N", sort=ordine, title=None,
                axis=alt.Axis(labelAngle=-30, labelLimit=170, labelOverlap=False, labelFontSize=12)),
        y=alt.Y("da:Q", title="€"), y2="a:Q",
        color=alt.Color("tipo:N", legend=None, scale=alt.Scale(domain=["saldo", "entra", "esce", "reale"],
                                                              range=["#4f7cac", "#2e7d32", "#7B1E3A", "#c9a227"])),
        tooltip=[alt.Tooltip("voce:N", title="Voce"), alt.Tooltip("importo:Q", title="€", format=",.0f")])
    testo = alt.Chart(g).mark_text(dy=-8, fontSize=11).encode(
        x=alt.X("voce:N", sort=ordine), y=alt.Y("max_y:Q"),
        text=alt.Text("importo:Q", format=",.0f")).transform_calculate(max_y="max(datum.da, datum.a)")
    st.altair_chart((barre + testo).properties(height=380), width="stretch")
    st.caption("Blu: liquidità di partenza e quella calcolata · verde: denaro entrato · bordeaux: denaro uscito · "
               "oro: liquidità reale dalle fotografie del patrimonio.")

    tab = pd.DataFrame([{"Voce": n, "Importo": v} for n, v in voci])
    tab.loc[len(tab)] = {"Voce": "Variazione della liquidità", "Importo": sum(v for _, v in voci)}
    st.dataframe(tab.style.format({"Importo": _euro})
                 .map(lambda v: "color:#c62828" if isinstance(v, float) and v < 0 else "", subset=["Importo"])
                 .apply(lambda r: ["font-weight:700" if r.iloc[0].startswith("Variazione") else "" for _ in r], axis=1),
                 hide_index=True, width="content")

    st.markdown("##### 🏦 Liquidità per banca")
    per_banca = []
    for b in banche:
        i = inizio_df[inizio_df["istituto"] == b]
        f = fine_df[fine_df["istituto"] == b]
        per_banca.append({"Banca": b,
                          f"Al 31/12/{anno - 1}": _euro(i["liquidita"].iloc[0]) if len(i) else "—",
                          "Ultima fotografia": f"{f['data'].iloc[0]:%d/%m/%Y}" if len(f) else "—",
                          "Liquidità reale": _euro(f["liquidita"].iloc[0]) if len(f) else "—",
                          "Variazione": _euro(f["liquidita"].iloc[0] - i["liquidita"].iloc[0])
                          if len(i) and len(f) else "—"})
    st.dataframe(pd.DataFrame(per_banca), hide_index=True, width="content")
    with st.expander("➕ Calcolata e reale banca per banca: dove sta la differenza"):
        _liquidita_calcolata_per_banca(df, anno, banche, inizio_df, fine_df)
    avvisi = []
    for b in banche:
        f = fine_df[fine_df["istituto"] == b]
        if f.empty:
            avvisi.append(f"**{b}**: nessuna fotografia nel {anno}")
        elif len(f) and (pd.Timestamp(fine) - f["data"].iloc[0]).days > 20:
            avvisi.append(f"**{b}**: ultima fotografia del {f['data'].iloc[0]:%d/%m/%Y}")
        elif len(f) and f["liquidita"].iloc[0] == 0 and b in set(inizio_df["istituto"]):
            avvisi.append(f"**{b}**: nell'ultima fotografia manca il saldo del conto")
    if avvisi:
        st.warning("Per un confronto preciso aggiorna in 🏦 Patrimonio: " + "; ".join(avvisi) + ".")
    st.caption("La differenza non spiegata può dipendere da: movimenti non ancora registrati o caricati, "
               "fotografie del patrimonio fatte in giorni diversi da quelli dei movimenti, conti non presenti nel "
               "patrimonio (es. Wise, contanti), cambi delle valute estere (fiorini).")

    st.divider()
    _blocco_investimenti(df, anno, fine, inizio_df, fine_df, voci, liq_reale, liq_calcolata)


def _liquidita_calcolata_per_banca(df: pd.DataFrame, anno: int, banche: list, inizio_df: pd.DataFrame,
                                   fine_df: pd.DataFrame) -> None:
    """Liquidità calcolata di ogni banca (inizio + movimenti registrati con i suoi metodi) accanto a quella reale."""
    x = df[df["anno"] == anno]
    # giroconti: importo > 0 = uscito da quella banca, < 0 = entrato
    segno = [1 if c == "Disinvestimenti" or t == "Entrata" else
             (-1 if t in ("Spesa corrente", "Tasse", "Assicurazione", "Investimento") or c == "Giroconto" else 0)
             for t, c in zip(x["tipo"], x["categoria"])]
    banca_metodo = {r["nome"]: r["banca"] for r in db.leggi("SELECT nome, banca FROM pat_metodi") if r["banca"]}
    x = x.assign(netto=x["importo"] * segno,
                 banca=[b if isinstance(b, str) and b else banca_metodo.get(m) or
                        (istituto_di(m, d) if isinstance(m, str) and m.strip() else "Altro")
                        for b, m, d in zip(x["banca"] if "banca" in x.columns else [None] * len(x),
                                           x["metodo"], x["descrizione"])])
    x = x[x["netto"] != 0]
    righe = []
    for b in banche + sorted(set(x["banca"]) - set(banche)):
        i = inizio_df[inizio_df["istituto"] == b]
        f = fine_df[fine_df["istituto"] == b]
        mov = x[x["banca"] == b]
        if b not in banche and mov.empty:
            continue
        ini = float(i["liquidita"].iloc[0]) if len(i) else 0.0
        calc = ini + float(mov["netto"].sum())
        reale = float(f["liquidita"].iloc[0]) if len(f) else None
        righe.append({"Banca": b if b in banche else f"{b} (senza conto nel patrimonio)",
                      f"Al 31/12/{anno - 1}": ini, "Entrato": float(mov.loc[mov["netto"] > 0, "netto"].sum()),
                      "Uscito": -float(mov.loc[mov["netto"] < 0, "netto"].sum()), "Calcolata": calc,
                      "Reale": reale, "Differenza": None if reale is None else reale - calc,
                      "Reale al": f["data"].iloc[0].date() if len(f) else None})
    t = pd.DataFrame(righe)
    if t.empty:
        return
    tot = {"Banca": "TOTALE", **{c: t[c].sum(min_count=1) for c in t.columns if c not in ("Banca", "Reale al")}}
    if t["Reale"].isna().any():   # senza la liquidità reale di tutte, il totale non è confrontabile
        tot["Reale"] = tot["Differenza"] = None
    t = pd.concat([t, pd.DataFrame([tot])], ignore_index=True)
    euro = st.column_config.NumberColumn(format="euro")
    st.dataframe(t, hide_index=True, width="stretch",
                 column_config={c: euro for c in t.columns if c not in ("Banca", "Reale al")}
                 | {"Reale al": st.column_config.DateColumn(format="DD/MM/YYYY")})
    st.caption("Calcolata = saldo al 31/12 + entrate e disinvestimenti − spese, tasse, premi e investimenti "
               "± giroconti tra i tuoi conti. Ogni movimento conta sulla banca dell'estratto da cui è arrivato, "
               "altrimenti su quella del suo metodo di pagamento (⚙️ Categorie e metodi → colonna Banca). I giroconti si registrano dal 🔍 Controllo estratti: se ne manca "
               "qualcuno, la differenza si sposta da una banca all'altra ma nel totale si annulla; se un giroconto è "
               "registrato da una parte sola, il totale di questa tabella non coincide con la liquidità calcolata in "
               "alto: carica anche l'estratto dell'altra banca. Una banca con la fotografia vecchia ha la differenza "
               "dei movimenti registrati dopo quella data.")


def istituto_versamento(r) -> str:
    """Istituto in cui finisce un versamento: per le polizze conta la compagnia, non la banca che paga."""
    d = str(r["descrizione"] or "").upper()
    if r["categoria"] == "Polizze vita e previdenza":
        if "GENERALI" in d:
            return "Generali"
        if "ANIMA" in d or "ARTI" in d and "MESTIERI" in d:
            return patrimonio.ISTITUTO_ANIMA
    return istituto_di(r["metodo"], r["descrizione"])


def _blocco_investimenti(df, anno, fine, inizio_df, fine_df, voci, liq_reale, liq_calcolata) -> None:
    """2 · rendimento degli investimenti per istituto; 3 · sintesi: da dove viene la crescita del patrimonio."""
    st.markdown("#### 📈 Gli investimenti: quanto hanno reso")
    st.caption("Per ogni banca o compagnia: **valore a inizio anno + versamenti netti = valore senza rendimento**; "
               "la differenza con il **valore di oggi** è il **rendimento di mercato** (plusvalenze anche non "
               "realizzate, proventi reinvestiti nei fondi, rivalutazione delle polizze). Versamenti netti = "
               "investito − disinvestito + premi di polizze vita e previdenza. Cedole e dividendi incassati sul "
               "conto sono a parte: sono già tra le entrate.")
    x = df[(df["anno"] == anno)].copy()
    if x.empty:
        return
    x["ist"] = [istituto_versamento(r) for _, r in x.iterrows()]
    confrontabili = sorted(set(inizio_df["istituto"]) & set(fine_df["istituto"]))
    righe = []
    for b in confrontabili:
        i = inizio_df[inizio_df["istituto"] == b].iloc[0]
        f = fine_df[fine_df["istituto"] == b].iloc[0]
        m = x[(x["ist"] == b) & (x["data"] <= f["data"])]
        investito = float(m[m["tipo"] == "Investimento"]["importo"].sum())
        disinvestito = float(m[m["categoria"] == "Disinvestimenti"]["importo"].sum())
        premi = float(m[m["categoria"] == "Polizze vita e previdenza"]["importo"].sum())
        rendite = float(m[m["categoria"] == "Rendite finanziarie"]["importo"].sum())
        contr = db.leggi("SELECT data, importo FROM pat_contributi WHERE istituto=? AND data > ? AND data <= ?",
                         (b, f"{i['data']:%Y-%m-%d}", f"{f['data']:%Y-%m-%d}"))
        contributi = float(sum(c["importo"] for c in contr))
        versamenti = investito - disinvestito + premi + contributi
        # capitale medio investito (metodo di Dietz): ogni versamento pesa per il tempo in cui è rimasto investito
        giorni = max((f["data"] - i["data"]).days, 1)
        flussi = [(r["data"], r["importo"] * (-1 if r["categoria"] == "Disinvestimenti" else 1))
                  for _, r in m[(m["tipo"] == "Investimento") | (m["categoria"].isin(["Disinvestimenti",
                                                                                     "Polizze vita e previdenza"]))].iterrows()]
        flussi += [(pd.Timestamp(c["data"]), c["importo"]) for c in contr]
        capitale_medio = float(i["investito"]) + sum(
            v * max(0, min(1, (f["data"] - pd.Timestamp(dt)).days / giorni)) for dt, v in flussi)
        if abs(i["investito"]) < 1 and abs(f["investito"]) < 1 and abs(versamenti) < 1:
            continue        # solo conto corrente (es. Wise): niente investimenti
        rendimento = float(f["investito"]) - float(i["investito"]) - versamenti
        base = capitale_medio
        righe.append({"Banca / compagnia": b, "Valore 31/12": float(i["investito"]), "Versamenti netti": versamenti,
                      "Valore oggi": float(f["investito"]), "Al": f"{f['data']:%d/%m/%Y}",
                      "Rendimento di mercato": rendimento,
                      "% mercato": rendimento / base if base > 0 else None,
                      "Cedole e dividendi": rendite, "contributi": contributi, "base": capitale_medio})
    if not righe:
        st.info("Servono le fotografie del patrimonio a inizio anno e di quest'anno.")
        return
    t = pd.DataFrame(righe)
    tot = {"Banca / compagnia": "TOTALE", "Al": ""}
    for k in ("Valore 31/12", "Versamenti netti", "Valore oggi", "Rendimento di mercato", "Cedole e dividendi",
              "contributi", "base"):
        tot[k] = t[k].sum()
    base_tot = tot["base"]
    tot["% mercato"] = tot["Rendimento di mercato"] / base_tot if base_tot > 0 else None
    t.loc[len(t)] = tot

    c = st.columns(4)
    c[0].metric(f"💼 Investimenti al 31/12/{anno - 1}", _euro0(tot["Valore 31/12"]))
    c[1].metric("➕ Versamenti netti", _euro0(tot["Versamenti netti"]))
    c[2].metric("📊 Valore oggi", _euro0(tot["Valore oggi"]))
    c[3].metric("🌱 Rendimento di mercato", _euro0(tot["Rendimento di mercato"]),
                (f"{tot['% mercato']:+.1%}".replace(".", ",") if tot["% mercato"] is not None else None),
                help="Valore oggi − valore a inizio anno − versamenti netti. La percentuale è calcolata sul "
                     "capitale medio investito: ogni versamento conta per il tempo in cui è rimasto investito "
                     "(es. un acquisto di marzo pesa circa per i tre quarti dell'anno).")
    vista = t.drop(columns=["contributi", "base"]).copy()
    vista["% mercato"] = vista["% mercato"].map(lambda v: "" if v is None or pd.isna(v) else
                                                f"{v:+.1%}".replace(".", ","))
    nomi = {"Banca / compagnia": "Istituto", "Valore 31/12": f"31/12/{anno - 1}", "Versamenti netti": "Versamenti",
            "Valore oggi": "Oggi", "Rendimento di mercato": "Rendimento", "% mercato": "%",
            "Cedole e dividendi": "Cedole/div."}
    vista = vista.rename(columns=nomi)
    col_euro = [nomi[k] for k in ("Valore 31/12", "Versamenti netti", "Valore oggi", "Rendimento di mercato",
                                  "Cedole e dividendi")]
    st.dataframe(vista.style.format({k: _euro0 for k in col_euro})
                 .map(lambda v: "color:#c62828" if isinstance(v, float) and v < 0 else "",
                      subset=["Rendimento"])
                 .apply(lambda r: ["font-weight:700" if r.iloc[0] == "TOTALE" else "" for _ in r], axis=1),
                 hide_index=True, width="stretch")
    st.caption("I versamenti comprendono anche TFR e contributi in busta paga registrati in 📥 Importa / Esporta → "
               "Contributi al fondo pensione" + (f" ({_euro0(tot['contributi'])} quest'anno)" if tot["contributi"] else
               ": per ora nessuno, quindi per i fondi pensione il rendimento è sovrastimato") +
               ". Le polizze contano al valore di riscatto. I fiorini sono convertiti al cambio della fotografia.")

    with st.expander("🔎 Dettaglio per prodotto: guadagno di ogni titolo, fondo, ETF e certificato"):
        utili = df[(df["tipo"] == "Investimento") | df["categoria"].isin(["Disinvestimenti",
                                                                         "Polizze vita e previdenza"])].copy()
        utili["ist"] = [istituto_versamento(r) for _, r in utili.iterrows()]
        posizioni.sezione_dettaglio(utili)

    # ---- 3 · sintesi
    st.divider()
    st.markdown("#### 🧭 In sintesi: perché il patrimonio è cambiato")
    ini_tot = float(inizio_df[inizio_df["istituto"].isin(confrontabili)][["liquidita", "investito"]].sum().sum())
    fin_tot = float(fine_df[fine_df["istituto"].isin(confrontabili)][["liquidita", "investito"]].sum().sum())
    d = dict(voci)
    entrate_lavoro = d["Stipendi"] + d["Altre entrate e rimborsi"]
    protezione = float(x[(x["tipo"] == "Assicurazione") & (x["categoria"] != "Polizze vita e previdenza")]["importo"].sum())
    componenti = [("Stipendi e entrate", entrate_lavoro), ("Cedole e dividendi", d["Rendite finanziarie"]),
                  ("Spese correnti", d["Spese correnti"]), ("Tasse e addebiti", d["Tasse e addebiti"]),
                  ("Assicurazioni", -protezione),
                  ("TFR in busta paga", float(tot["contributi"])),
                  ("Mercati", float(tot["Rendimento di mercato"]))]
    spiegato = sum(v for _, v in componenti)
    altro = (fin_tot - ini_tot) - spiegato
    componenti.append(("Non spiegato", altro))
    risparmio = (entrate_lavoro + d["Rendite finanziarie"] + d["Spese correnti"] + d["Tasse e addebiti"] - protezione
                 + float(tot["contributi"]))

    c = st.columns(4)
    c[0].metric(f"🏛️ Patrimonio al 31/12/{anno - 1}", _euro0(ini_tot))
    c[1].metric("🏛️ Patrimonio oggi", _euro0(fin_tot), ("-" if fin_tot < ini_tot else "+") + _euro0(abs(fin_tot - ini_tot)))
    c[2].metric("🐷 Dal risparmio", _euro0(risparmio),
                help="Entrate (comprese cedole e dividendi) − spese correnti − tasse − assicurazioni di protezione "
                     "+ TFR e contributi versati in busta paga al fondo pensione")
    c[3].metric("🌱 Dai mercati", _euro0(tot["Rendimento di mercato"]))
    if abs(fin_tot - ini_tot) > 1:
        quota = risparmio / (fin_tot - ini_tot)
        st.markdown(f"Il patrimonio è cambiato di **{_euro0(fin_tot - ini_tot)}**: "
                    f"**{_euro0(risparmio)}** dal tuo risparmio e **{_euro0(tot['Rendimento di mercato'])}** "
                    f"dall'andamento dei mercati" + (f" (resto non spiegato: {_euro0(altro)})" if abs(altro) > 500 else "")
                    + ".")
    righe, cumul = [{"voce": f"31/12/{anno - 1}", "da": 0, "a": ini_tot, "tipo": "saldo",
                     "importo": ini_tot}], ini_tot
    for nome, v in componenti:
        if abs(v) < 0.5:
            continue
        righe.append({"voce": nome, "da": cumul, "a": cumul + v, "tipo": "entra" if v > 0 else "esce", "importo": v})
        cumul += v
    righe.append({"voce": "Oggi", "da": 0, "a": fin_tot, "tipo": "saldo", "importo": fin_tot})
    g = pd.DataFrame(righe)
    ordine = list(g["voce"])
    livelli = list(g.loc[g["tipo"] != "saldo", "da"]) + list(g["a"])
    minimo = max(0.0, min(livelli) - 0.25 * (max(livelli) - min(livelli) + 1))
    g["da"] = g["da"].where(g["tipo"] != "saldo", minimo)
    barre = alt.Chart(g).mark_bar(size=38).encode(
        x=alt.X("voce:N", sort=ordine, title=None,
                axis=alt.Axis(labelAngle=0, labelLimit=120, labelOverlap=False, labelFontSize=12)),
        y=alt.Y("da:Q", title="€", scale=alt.Scale(domainMin=minimo, zero=False)), y2="a:Q",
        color=alt.Color("tipo:N", legend=None, scale=alt.Scale(domain=["saldo", "entra", "esce"],
                                                              range=["#4f7cac", "#2e7d32", "#7B1E3A"])),
        tooltip=[alt.Tooltip("voce:N", title="Voce"), alt.Tooltip("importo:Q", title="€", format=",.0f")])
    testo = alt.Chart(g).mark_text(dy=-8, fontSize=11).encode(
        x=alt.X("voce:N", sort=ordine), y=alt.Y("max_y:Q"),
        text=alt.Text("importo:Q", format=",.0f")).transform_calculate(max_y="max(datum.da, datum.a)")
    st.altair_chart((barre + testo).properties(height=380), width="stretch")
    st.caption("Il patrimonio comprende conti, investimenti, polizze e fondi pensione delle banche e compagnie "
               "presenti sia a inizio anno sia oggi. Investire o disinvestire non cambia il patrimonio (sposta "
               "soldi dal conto agli investimenti); lo cambiano il risparmio e i mercati. «Non spiegato» "
               "raccoglie movimenti mancanti, fotografie in date diverse e versamenti non registrati (es. TFR).")


# ==========================================================================
# Sezione: categorie e metodi di pagamento
# ==========================================================================
def sezione_impostazioni() -> None:
    st.markdown("##### Categorie")
    st.caption("Il **tipo** decide dove finisce la categoria nei riepiloghi: Spesa corrente, Tasse, "
               "Investimento, Entrata o Giroconto (trasferimento tra conti tuoi, non conteggiato).")
    cats = db.leggi_df("SELECT id, icona, nome, tipo, attiva FROM pat_categorie ORDER BY ordine, nome")
    cats["attiva"] = cats["attiva"].astype(bool)
    ed = st.data_editor(cats, hide_index=True, num_rows="dynamic", width="stretch", key="pi_cat",
                        column_config={"id": None, "icona": st.column_config.TextColumn("Icona", width="small"),
                                       "nome": "Nome", "tipo": st.column_config.SelectboxColumn("Tipo", options=TIPI,
                                                                                                required=True),
                                       "attiva": "Attiva"})
    st.markdown("##### Metodi di pagamento")
    met = db.leggi_df("SELECT id, nome, tipo, banca, attivo FROM pat_metodi ORDER BY ordine, nome")
    met["attivo"] = met["attivo"].astype(bool)
    banche_opz = sorted({r["nome"] for r in db.leggi("SELECT nome FROM pat_istituti WHERE attivo=1")}
                        | {"Fineco", "K&H", "Mediobanca Premier", "Wise"})
    em = st.data_editor(met, hide_index=True, num_rows="dynamic", width="stretch", key="pi_met",
                        column_config={"id": None, "nome": "Nome",
                                       "tipo": st.column_config.SelectboxColumn(
                                           "Tipo", options=["Carta", "Conto", "Contanti", "Altro"]),
                                       "banca": st.column_config.SelectboxColumn(
                                           "Banca", options=banche_opz,
                                           help="Conto da cui escono o su cui arrivano i soldi: serve al confronto "
                                                "della liquidità banca per banca. Vuoto per i contanti."),
                                       "attivo": "Attivo"})
    st.caption("Disattiva invece di eliminare: i movimenti già registrati conservano categoria e metodo. "
               "**Banca**: per i metodi generici (Bonifico, Bancomat, SDD) vale quando il movimento non arriva da un "
               "estratto; i movimenti caricati dagli estratti tengono la banca dell'estratto.")
    if st.button("💾 Salva categorie e metodi", type="primary"):
        with db.connessione() as conn:
            for k, r in ed.reset_index(drop=True).iterrows():
                if not str(r["nome"] or "").strip():
                    continue
                if pd.isna(r["id"]):
                    conn.execute("INSERT OR IGNORE INTO pat_categorie (nome, tipo, icona, ordine, attiva) "
                                 "VALUES (?,?,?,?,?)", (r["nome"].strip(), r["tipo"] or "Spesa corrente",
                                                        r["icona"], k, int(bool(r["attiva"]))))
                else:
                    conn.execute("UPDATE pat_categorie SET nome=?, tipo=?, icona=?, ordine=?, attiva=? WHERE id=?",
                                 (r["nome"].strip(), r["tipo"], r["icona"], k, int(bool(r["attiva"])), int(r["id"])))
            for k, r in em.reset_index(drop=True).iterrows():
                if not str(r["nome"] or "").strip():
                    continue
                if pd.isna(r["id"]):
                    conn.execute("INSERT OR IGNORE INTO pat_metodi (nome, tipo, ordine, attivo, banca) "
                                 "VALUES (?,?,?,?,?)", (r["nome"].strip(), r["tipo"], k, int(bool(r["attivo"])),
                                                        r["banca"] if isinstance(r["banca"], str) else None))
                else:
                    conn.execute("UPDATE pat_metodi SET nome=?, tipo=?, ordine=?, attivo=?, banca=? WHERE id=?",
                                 (r["nome"].strip(), r["tipo"], k, int(bool(r["attivo"])),
                                  r["banca"] if isinstance(r["banca"], str) and r["banca"] else None, int(r["id"])))
        _flash("Categorie e metodi salvati.")
        st.rerun()


# ==========================================================================
# Sezione: importa / esporta
# ==========================================================================
def leggi_file_movimenti(file) -> pd.DataFrame:
    """Legge un Excel con colonne Data, Descrizione, Importo, Metodo, Categoria (Note facoltativa)."""
    df = pd.read_excel(file)
    df.columns = [str(c).strip().lower() for c in df.columns]
    mancano = [c for c in ("data", "descrizione", "importo", "metodo") if c not in df.columns]
    if mancano:
        raise ValueError("Nel file mancano le colonne: " + ", ".join(mancano))
    df = df.dropna(subset=["data", "importo"])
    df["data"] = pd.to_datetime(df["data"], dayfirst=True, errors="coerce").dt.date
    df = df.dropna(subset=["data"])
    df["descrizione"] = df["descrizione"].astype(str).str.strip().str.upper()
    df["importo"] = pd.to_numeric(df["importo"], errors="coerce")
    df = df[df["importo"].notna() & (df["importo"] != 0)]
    df["metodo"] = df["metodo"].astype(str).str.strip().map(lambda m: ALIAS_METODI.get(m.upper(), m))
    if "categoria" not in df.columns:
        df["categoria"] = None
    df["categoria"] = df.apply(lambda r: r["categoria"] if isinstance(r["categoria"], str) and r["categoria"].strip()
                               else suggerisci_categoria(r["descrizione"]) or "Altro", axis=1)
    # Importi negativi = denaro ricevuto: rimborso, oppure riduzione di un costo (sconti, fondo sanitario…)
    neg = df["importo"] < 0
    df["verso"] = ["entrata" if n else "uscita" for n in neg]
    df.loc[neg, "categoria"] = [regole.categoria_rettifica(d, True) or "Rimborsi" for d in df.loc[neg, "descrizione"]]
    df["importo"] = df["importo"].abs().round(2)
    if "note" not in df.columns:
        df["note"] = None
    return df[["data", "descrizione", "importo", "metodo", "categoria", "note", "verso"]]


def importa_movimenti(df: pd.DataFrame, origine: str = "import", salta_uguali: bool = True) -> tuple[int, int]:
    """Inserisce i movimenti saltando quelli già presenti (stessa data, descrizione, importo e metodo).
    salta_uguali=False: dal Controllo estratti, dove l'abbinamento uno a uno ha già escluso quelli presenti
    (due operazioni identiche lo stesso giorno, es. due biglietti da 194,98 €, sono entrambe vere)."""
    with db.connessione() as conn:
        for nome in set(df["metodo"]) - set(_ids("pat_metodi")):
            conn.execute("INSERT OR IGNORE INTO pat_metodi (nome, tipo, ordine, attivo) VALUES (?, 'Altro', 99, 1)",
                         (nome,))
        for nome in set(df["categoria"]) - set(_ids("pat_categorie")):
            conn.execute("INSERT OR IGNORE INTO pat_categorie (nome, tipo, ordine) VALUES (?, 'Spesa corrente', 99)",
                         (nome,))
    cid, mid = _ids("pat_categorie"), _ids("pat_metodi")
    esistenti = Counter((r["data"], r["descrizione"], round(r["importo"], 2), r["metodo_id"])
                        for r in db.leggi("SELECT data, descrizione, importo, metodo_id FROM pat_movimenti"))
    nuovi, saltati = [], 0
    if "verso" not in df.columns:
        df = df.assign(verso=None)
    tipi = _mappa_tipi()
    df = df.assign(importo=[importo_firmato(i, v, c, tipi) for i, v, c in zip(df["importo"], df["verso"],
                                                                               df["categoria"])])
    for r in df.itertuples():
        chiave = (r.data.isoformat(), r.descrizione, round(r.importo, 2), mid[r.metodo])
        if salta_uguali and esistenti[chiave] > 0:
            esistenti[chiave] -= 1
            saltati += 1
            continue
        banca = getattr(r, "banca", None)
        nuovi.append((r.data.isoformat(), r.descrizione, round(r.importo, 2), cid[r.categoria], mid[r.metodo],
                      r.note if isinstance(r.note, str) and r.note.strip() else None, origine,
                      banca if isinstance(banca, str) and banca else None))
    db.esegui_molti("""INSERT INTO pat_movimenti (data, descrizione, importo, categoria_id, metodo_id, note, origine,
                                                  banca) VALUES (?,?,?,?,?,?,?,?)""", nuovi)
    return len(nuovi), saltati


def _sezione_fasi() -> None:
    st.markdown("##### 🩺 Rimborsi FASI")
    st.caption("Carica i **prospetti di liquidazione FASI** (PDF, anche più insieme). Il rimborso viene registrato "
               "come riduzione della categoria **Salute e benessere** (se il bonifico del FASI è già stato importato "
               "dall'estratto Fineco, lo converto, senza doppioni) e ogni fattura viene collegata alla spesa che "
               "avevi registrato, con una nota che riporta il costo netto.")
    v = st.session_state.get("pf_v", 0)
    files = st.file_uploader("Prospetti FASI", type=["pdf"], accept_multiple_files=True, key=f"pf_file_{v}")
    if files:
        pratiche, errori = [], []
        for f in files:
            try:
                pratiche.append(fasi.leggi_pdf(f))
            except Exception as e:
                errori.append(f"{f.name}: {e}")
        for e in errori:
            st.error(e)
        if pratiche:
            tabella, piano = fasi.anteprima(pratiche)
            tot_pag, tot_rimb = tabella["Pagato"].sum(), tabella["Rimborsato"].sum()
            st.success(f"{len(pratiche)} pratiche · {len(tabella)} fatture · pagati {_euro(tot_pag)}, rimborsati "
                       f"{_euro(tot_rimb)} → costo netto {_euro(tot_pag - tot_rimb)}")
            for voce in piano:
                p = voce["pratica"]
                if voce["rimborso"]:
                    st.caption(f"Pratica {p['pratica']}: bonifico già presente "
                               f"({pd.to_datetime(voce['rimborso']['data']):%d/%m/%Y}, "
                               f"{_euro(abs(voce['rimborso']['importo']))}) → verrà convertito in riduzione di Salute.")
                else:
                    st.caption(f"Pratica {p['pratica']}: bonifico non ancora registrato → lo aggiungo io "
                               f"({_euro(p['liquidato'])}, valuta {p['data_valuta']:%d/%m/%Y}).")
            st.dataframe(tabella, hide_index=True, width="stretch",
                         column_config={k: st.column_config.NumberColumn(k, format="localized", step=0.01)
                                        for k in ("Pagato", "Rimborsato", "Costo netto")})
            if st.button("🩺 Applica i rimborsi FASI", type="primary"):
                db.backup(f"prima_fasi_{datetime.now():%Y%m%d_%H%M}.db")
                n, collegate = fasi.applica(piano, _ids("pat_metodi").get("Conto Fineco"),
                                            _ids("pat_categorie")[fasi.CATEGORIA])
                _flash(f"Rimborsi FASI registrati: {n} pratiche, {collegate} fatture collegate alle spese.", "🩺")
                st.session_state["pf_v"] = v + 1
                st.rerun()
    storico = fasi.storico()
    if not storico.empty:
        with st.expander(f"🗂️ Rimborsi FASI registrati ({storico['Pratica'].nunique()} pratiche, "
                         f"{_euro(storico['Rimborsato'].sum())})"):
            storico["Accredito"] = pd.to_datetime(storico["Accredito"]).dt.strftime("%d/%m/%Y")
            storico["Data fattura"] = pd.to_datetime(storico["Data fattura"]).dt.strftime("%d/%m/%Y")
            st.dataframe(storico, hide_index=True, width="stretch",
                         column_config={k: st.column_config.NumberColumn(k, format="localized", step=0.01)
                                        for k in ("Pagato", "Rimborsato", "Costo netto")})


COLONNE_COLLEGAMENTI = ["Spesa data", "Spesa descrizione", "Spesa importo", "Rimborso data",
                        "Rimborso descrizione", "Rimborso importo", "Importo collegato"]


def _trova_movimento(data_m, descrizione: str, importo: float) -> int | None:
    """Movimento con stessa data e importo (e, se ce n'è più d'uno, stessa descrizione)."""
    giorno = pd.to_datetime(data_m, dayfirst=True).date().isoformat()
    righe = db.leggi("SELECT id, descrizione FROM pat_movimenti WHERE data=? AND abs(importo - ?) < 0.006",
                     (giorno, float(importo)))
    if len(righe) == 1:
        return righe[0]["id"]
    uguali = [r for r in righe if r["descrizione"].strip().upper() == str(descrizione).strip().upper()]
    return uguali[0]["id"] if len(uguali) >= 1 else None


def _sezione_collegamenti_file() -> None:
    st.markdown("##### 🔗 Collegamenti rimborsi da file")
    st.caption("Collega in blocco rimborsi e spese già registrati, da un file Excel con le colonne: "
               + ", ".join(f"**{c}**" for c in COLONNE_COLLEGAMENTI) + ". Ogni riga collega un rimborso a una "
               "spesa per l'importo indicato. I collegamenti restano visibili in 📅 Spese mensili → 📒 Rimborsi "
               "collegati, e si possono scollegare come quelli fatti a mano.")
    v = st.session_state.get("pcf_v", 0)
    f = st.file_uploader("File dei collegamenti", type=["xlsx"], key=f"pcf_file_{v}")
    if not f:
        return
    try:
        t = pd.read_excel(f)
    except Exception as e:
        st.error(f"File non leggibile: {e}")
        return
    mancano = [c for c in COLONNE_COLLEGAMENTI if c not in t.columns]
    if mancano:
        st.error("Mancano le colonne: " + ", ".join(mancano))
        return
    righe, piano = [], []
    for _, r in t.dropna(subset=["Spesa importo", "Rimborso importo"]).iterrows():
        sid = _trova_movimento(r["Spesa data"], r["Spesa descrizione"], r["Spesa importo"])
        rid = _trova_movimento(r["Rimborso data"], r["Rimborso descrizione"], r["Rimborso importo"])
        ok = sid is not None and rid is not None
        righe.append({"": "✅" if ok else "❌", "Spesa": f"{pd.to_datetime(r['Spesa data'], dayfirst=True):%d/%m/%Y} "
                      f"{r['Spesa descrizione']} · {_euro(r['Spesa importo'])}",
                      "Rimborso": f"{pd.to_datetime(r['Rimborso data'], dayfirst=True):%d/%m/%Y} "
                      f"{r['Rimborso descrizione']} · {_euro(r['Rimborso importo'])}",
                      "Collegato": _euro(r["Importo collegato"]),
                      "Esito": "pronto" if ok else ("spesa non trovata" if sid is None else "rimborso non trovato")})
        if ok:
            piano.append((rid, sid, round(float(r["Importo collegato"]), 2)))
    st.dataframe(pd.DataFrame(righe), hide_index=True, width="stretch")
    if piano and st.button(f"🔗 Crea {len(piano)} collegamenti", type="primary", key=f"pcf_ok_{v}"):
        db.backup(f"prima_collegamenti_{datetime.now():%Y%m%d_%H%M}.db")
        with db.connessione() as conn:
            conn.executemany("""INSERT INTO pat_rimborsi (rimborso_id, spesa_id, importo, origine) VALUES (?,?,?,'file')
                                ON CONFLICT (rimborso_id, spesa_id) DO UPDATE SET importo = excluded.importo,
                                origine = excluded.origine""", piano)
        _flash(f"Collegamenti creati: {len(piano)}", "🔗")
        st.session_state["pcf_v"] = v + 1
        st.rerun()


def leggi_contributi_anima(file) -> pd.DataFrame:
    """Foglio «Fondi Pensione» dell'export Anima (export-transactions.xlsx): contributi TFR, azienda e iscritto."""
    file.seek(0)
    x = pd.ExcelFile(file)
    foglio = next((f for f in x.sheet_names if "pension" in f.lower()), None)
    if not foglio:
        raise ValueError("Nel file non c'è il foglio «Fondi Pensione».")
    d = pd.read_excel(x, sheet_name=foglio)
    d.columns = [str(c).strip() for c in d.columns]
    d = d[d["Causale"].astype(str).str.lower().str.startswith("contribut")].copy()
    d["data"] = pd.to_datetime(d["Data"], dayfirst=True, errors="coerce").dt.date
    num = lambda c: pd.to_numeric(d.get(c, 0), errors="coerce").fillna(0)
    d["tfr"], d["azienda"], d["iscritto"] = num("Contributo TFR"), num("Contributo azienda"), num("Contributo iscritto")
    d["importo"] = (d["tfr"] + d["azienda"] + d["iscritto"]).round(2)
    d["dettaglio"] = [f"{r.get('Comparto', '')} · TFR {r.tfr:.2f} · azienda {r.azienda:.2f} · iscritto {r.iscritto:.2f}"
                      for _, r in d.iterrows()]
    return d[d["data"].notna() & (d["importo"] != 0)][["data", "importo", "dettaglio"]].reset_index(drop=True)


def _sezione_contributi() -> None:
    st.markdown("##### 🏢 Contributi al fondo pensione (TFR e azienda)")
    st.caption("Export dei movimenti dal sito **Anima** (*export-transactions.xlsx*): dal foglio «Fondi Pensione» "
               "prendo i contributi versati in busta paga (TFR, azienda, tuoi). Non passano dai tuoi conti, quindi "
               "non sono spese né movimenti: servono solo a calcolare il **rendimento reale** del fondo in 🔄 Flussi e "
               "rendimenti. Il foglio dei fondi comuni non serve: quelle sottoscrizioni arrivano già dal conto.")
    v = st.session_state.setdefault("pcon_v", 0)
    file = st.file_uploader("Export Anima", type=["xlsx"], key=f"pcon_file_{v}")
    if file:
        try:
            nuovi = leggi_contributi_anima(file)
        except Exception as e:
            st.error(f"Non riesco a leggere il file: {e}")
            return
        nomi = [i["nome"] for i in patrimonio.istituti()]
        predefinito = next((n for n in nomi if "anima" in n.lower() or "mestieri" in n.lower()),
                           "Mediobanca Premier" if "Mediobanca Premier" in nomi else (nomi[0] if nomi else ""))
        ist = st.selectbox("A quale istituto del patrimonio appartiene il fondo pensione?", nomi or [predefinito],
                           index=(nomi.index(predefinito) if predefinito in nomi else 0), key=f"pcon_ist_{v}")
        st.success(f"Letti **{len(nuovi)}** contributi dal {nuovi['data'].min():%d/%m/%Y} al "
                   f"{nuovi['data'].max():%d/%m/%Y} · totale **{_euro(nuovi['importo'].sum())}**")
        st.dataframe(nuovi.style.format({"importo": _euro}), hide_index=True, width="content")
        if st.button(f"⬆️ Registra {len(nuovi)} contributi", type="primary"):
            with db.connessione() as conn:
                prima = conn.total_changes
                conn.executemany("INSERT OR IGNORE INTO pat_contributi (istituto, data, importo, dettaglio) "
                                 "VALUES (?,?,?,?)", [(ist, r.data.isoformat(), float(r.importo), r.dettaglio)
                                                      for r in nuovi.itertuples()])
                n = conn.total_changes - prima
            _flash(f"Registrati {n} contributi" + (f" ({len(nuovi) - n} già presenti)" if len(nuovi) > n else "")
                   + ".", "🏢")
            st.session_state["pcon_v"] = v + 1
            st.rerun()
    tot = db.leggi("SELECT istituto, COUNT(*) AS n, SUM(importo) AS tot, MAX(data) AS al FROM pat_contributi "
                   "GROUP BY istituto")
    for r in tot:
        st.caption(f"Registrati per **{r['istituto']}**: {r['n']} contributi, {_euro(r['tot'])}, fino al "
                   f"{pd.to_datetime(r['al']):%d/%m/%Y}.")


def _sezione_ricevute() -> None:
    st.markdown("##### 🧾 Ricevute delle polizze")
    st.caption("Carica le **ricevute di pagamento dei premi** (PDF, es. Generali), anche più insieme. Trovo il "
               "pagamento corrispondente (stesso importo, pochi giorni dopo la ricevuta), lo metto nella categoria "
               "giusta (☂️ Polizze vita e previdenza o 🛡️ Assicurazioni) e aggiungo nelle note il prodotto e il "
               "numero di contratto, così in 💎 Investimenti e assicurazioni vedi per quale polizza hai pagato.")
    v = st.session_state.get("pr_v", 0)
    files = st.file_uploader("Ricevute", type=["pdf"], accept_multiple_files=True, key=f"pr_file_{v}")
    if not files:
        return
    piano, righe = [], []
    cid = _ids("pat_categorie")
    for f in files:
        try:
            ric = ricevute.leggi_pdf(f)
        except Exception as e:
            st.error(f"{f.name}: {e}")
            continue
        nota, categoria = ricevute.descrivi(ric)
        pag = ricevute.cerca_pagamento(ric)
        righe.append({"Ricevuta": f"{ric['data']:%d/%m/%Y} · {_euro(ric['totale'])}",
                      "Prodotto": nota.split(" · ")[0].replace("Prodotto: ", ""), "Categoria": categoria,
                      "Pagamento trovato": (f"{pd.to_datetime(pag['data']):%d/%m/%Y} {pag['descrizione']} "
                                            f"({pag['categoria']})" if pag else
                                            "— non trovato: carica prima l'estratto conto della carta o del conto")})
        if pag:
            piano.append((pag, nota, cid.get(categoria)))
    st.dataframe(pd.DataFrame(righe), hide_index=True, width="stretch")
    if piano and st.button(f"🧾 Applica a {len(piano)} pagamenti", type="primary"):
        with db.connessione() as conn:
            for pag, nota, categoria_id in piano:
                vecchia = pag["note"] or ""
                if "ricevuta " in vecchia and nota.split(" · ")[1] in vecchia:
                    nuova = vecchia
                else:
                    nuova = nota + (f" · {vecchia}" if vecchia else "")
                conn.execute("UPDATE pat_movimenti SET note=?, categoria_id=COALESCE(?, categoria_id) WHERE id=?",
                             (nuova, categoria_id, pag["id"]))
        _flash(f"Ricevute applicate: {len(piano)} pagamenti", "🧾")
        st.session_state["pr_v"] = v + 1
        st.rerun()


def _importazioni() -> None:
    """Elenco delle importazioni fatte (storico, estratti, controllo) con la possibilità di annullarle."""
    lotti = db.leggi("""SELECT m.origine, substr(m.creato, 1, 16) AS quando, COUNT(*) AS n,
                               SUM(CASE WHEN c.tipo='Entrata' THEN 0 ELSE m.importo END) AS uscite,
                               SUM(CASE WHEN c.tipo='Entrata' THEN m.importo ELSE 0 END) AS entrate,
                               MIN(m.data) AS dal, MAX(m.data) AS al
                        FROM pat_movimenti m LEFT JOIN pat_categorie c ON c.id=m.categoria_id
                        WHERE m.origine != 'manuale'
                        GROUP BY m.origine, substr(m.creato, 1, 16) ORDER BY quando DESC""")
    st.markdown("##### 🗂️ Importazioni effettuate")
    if not lotti:
        st.caption("Nessuna importazione.")
        return
    st.caption("Se un'importazione è sbagliata o doppia, puoi annullarla: vengono eliminati solo i movimenti "
               "aggiunti in quel momento (prima viene fatta una copia di sicurezza del database).")
    for i, l in enumerate(lotti):
        c = st.columns([2.2, 2.4, 1, 1.6, 1.6, 1.2])
        c[0].write(f"**{l['origine']}**")
        c[1].caption(f"il {pd.to_datetime(l['quando']):%d/%m/%Y %H:%M} · movimenti dal "
                     f"{pd.to_datetime(l['dal']):%d/%m/%Y} al {pd.to_datetime(l['al']):%d/%m/%Y}")
        c[2].write(f"{l['n']}")
        c[3].write(f"uscite {_euro0(l['uscite'] or 0)}")
        c[4].write(f"entrate {_euro0(l['entrate'] or 0)}")
        conferma = f"pie_conf_{i}_{l['quando']}"
        if st.session_state.get(conferma):
            if c[5].button("Conferma", key=f"{conferma}_si", type="primary"):
                db.backup(f"prima_annulla_import_{datetime.now():%Y%m%d_%H%M}.db")
                db.esegui("DELETE FROM pat_movimenti WHERE origine=? AND substr(creato,1,16)=?",
                          (l["origine"], l["quando"]))
                st.session_state.pop(conferma, None)
                _flash(f"Annullata l'importazione: eliminati {l['n']} movimenti.", "🗑️")
                st.rerun()
        elif c[5].button("🗑️ Annulla", key=f"{conferma}_btn"):
            st.session_state[conferma] = True
            st.rerun()


def esporta_excel(df: pd.DataFrame) -> bytes:
    out = df[["data", "descrizione", "importo", "metodo", "categoria", "tipo", "note"]].copy()
    out["data"] = out["data"].dt.date
    out.columns = ["Data", "Descrizione", "Importo", "Metodo", "Categoria", "Tipo", "Note"]
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        out.sort_values("Data").to_excel(w, index=False, sheet_name="Movimenti")
        ws = w.sheets["Movimenti"]
        for col, larg in zip("ABCDEFG", (12, 45, 12, 16, 30, 16, 30)):
            ws.column_dimensions[col].width = larg
        for cella in ws["A"][1:]:
            cella.number_format = "DD/MM/YYYY"
        for cella in ws["C"][1:]:
            cella.number_format = "#,##0.00"
        ws.freeze_panes = "A2"
    return buf.getvalue()


# Promemoria dei file da caricare: (cosa, file, dove lo scarichi, dove caricarlo, ogni quanto, fonte della data
# dell'ultimo dato presente). Solo descrizioni: nessun dato personale. «Dove lo scarichi» si può correggere
# dall'app (salvato in app_meta).
PROMEMORIA = [
    ("🏦 Fineco · movimenti", "Report estratto conto **dal 1° gennaio a oggi** (movements_….xlsx), creato **flaggando "
     "«Trading» e «Carta di credito»**: contiene conto, carta e compravendite di titoli",
     "Sito Fineco → Conto → Movimenti → Estratto conto / report → Excel",
     "🔍 Controllo estratti", "mese", ("Conto Fineco", "Carta Fineco")),
    ("🏦 Mediobanca · movimenti", "Lista movimenti del conto (.csv)",
     "Sito Mediobanca Premier → Conto → Movimenti → esporta CSV", "🔍 Controllo estratti", "mese",
     ("Conto Mediobanca",)),
    ("🇭🇺 K&H · movimenti", "Számlatörténet (.xls) di **ogni** conto: euro, fiorini, conto titoli",
     "K&H e-bank → Számlák → Számlatörténet → export", "🔍 Controllo estratti", "mese", ("Carta K&H", "Conto K&H")),
    ("🌍 Wise · movimenti", "Transaction history (.csv)", "Wise → Estratti conto → esporta CSV",
     "🔍 Controllo estratti", "mese", ("Carta Wise",)),
    ("🏛️ Fineco · patrimonio", "**Tutti e tre insieme**: Patrimonio totale (.xls, conto e P-Plan), Portafoglio del "
     "dossier principale (portafoglio-export.xls) e «financial-reporting» del dossier Advice (.xls)",
     "Fineco → Portafoglio → Patrimonio → Excel; Fineco → Portafoglio → esporta Excel; Fineco → Advice → "
     "Financial reporting → Excel", "🏦 Patrimonio → Fineco", "mese", ("foto", "Fineco")),
    ("🏛️ Mediobanca · patrimonio", "«I miei titoli» (.csv) **+ saldo del conto scritto a mano** nella riga Liquidità",
     "Sito Mediobanca Premier → Investimenti → I miei titoli → CSV", "🏦 Patrimonio → Mediobanca Premier", "mese",
     ("foto", "Mediobanca Premier")),
    ("🏛️ K&H · patrimonio", "Estratti PDF del conto in euro, in fiorini e del conto titoli",
     "K&H e-bank → Kivonatok (estratti) → PDF", "🏦 Patrimonio → K&H", "mese", ("foto", "K&H")),
    ("🏛️ Wise · patrimonio", "Saldo del conto, scritto a mano", "App Wise → saldo", "🏦 Patrimonio → Wise",
     "mese", ("foto", "Wise")),
    ("🛡️ Generali", "**Tutti insieme**: riepiloghi delle polizze vita, prospetto GenerAzione Previdente, riepiloghi "
     "Lungavita (PDF)", "Area clienti / app Generali → ogni polizza → Riepilogo (PDF)", "🏦 Patrimonio → Generali",
     "trimestre", ("foto", "Generali")),
    ("🏢 Arti & Mestieri · valore", "Estratto conto annuale (PDF, arriva in primavera); durante l'anno il valore "
     "dal sito, scritto a mano", "Sito Anima → Area riservata → Documenti / Posizione",
     "🏦 Patrimonio → Fondo pensione Arti & Mestieri", "trimestre", ("foto", patrimonio.ISTITUTO_ANIMA)),
    ("🏢 Arti & Mestieri · contributi", "Export dei movimenti (export-transactions.xlsx): TFR e contributi",
     "Sito Anima → Area riservata → Movimenti → esporta Excel", "📥 Importa / Esporta → Contributi al fondo pensione",
     "trimestre", "contributi"),
    ("📈 Fineco · rendimenti dell'anno", "**Rendicontazione Unica** (PDF), periodo **dal 1° gennaio al 31/12**: "
     "guadagno e rendimento di ogni prodotto", "Sito Fineco → Consulenza e investimenti → Report e Diagnosi",
     "🔄 Flussi e rendimenti → 🔎 Dettaglio per prodotto → 📅 Nell'anno", "anno", "rend_fineco"),
    ("📈 Mediobanca · rendiconto titoli", "**Rendiconto titoli** trimestrale (PDF): posizioni e movimenti del "
     "trimestre", "Sito Mediobanca Premier → Archivio → Rendiconti (o chiedilo all'advisor)",
     "🔄 Flussi e rendimenti → 🔎 Dettaglio per prodotto → 📅 Nell'anno", "trimestre", "rend_mb"),
    ("🩺 Rimborsi FASI", "PDF della liquidazione", "Area iscritti FASI / e-mail", "📥 Importa / Esporta → FASI",
     "quando arrivano", None),
    ("🧾 Ricevute Generali", "PDF delle quietanze", "E-mail Generali", "📥 Importa / Esporta → ricevute",
     "quando arrivano", None),
]
LIMITI = {"mese": 40, "trimestre": 100, "anno": 400}


def _dove_personalizzato() -> dict:
    import json
    try:
        return json.loads(db.leggi_valore("SELECT valore FROM app_meta WHERE chiave='promemoria_dove'") or "{}")
    except Exception:
        return {}


def _estratti_aggiornati() -> dict:
    """Metodo -> giorno fino al quale gli estratti caricati nel Controllo estratti sono completi."""
    import json
    try:
        return json.loads(db.leggi_valore("SELECT valore FROM app_meta WHERE chiave='estratti_aggiornati'") or "{}")
    except (ValueError, TypeError):
        return {}


def _segna_estratti_aggiornati(metodi: set, al: date) -> None:
    import json
    dati = _estratti_aggiornati()
    cambiato = False
    for m in metodi:   # vale la data scelta ora, anche se è prima di quella salvata in precedenza
        if m and dati.get(m) != al.isoformat():
            dati[m], cambiato = al.isoformat(), True
    if cambiato:
        db.esegui("INSERT OR REPLACE INTO app_meta (chiave, valore) VALUES ('estratti_aggiornati', ?)",
                  (json.dumps(dati),))


def _stato_promemoria() -> list[dict]:
    """Per ogni voce del promemoria: data dell'ultimo dato presente e stato (ok / da aggiornare / fermo / mai)."""
    # contano solo i movimenti arrivati dai file della banca: quelli inseriti a mano non dicono che
    # l'estratto è stato caricato
    ultimi = {r["nome"]: r["al"] for r in db.leggi(
        "SELECT m.nome, MAX(p.data) AS al FROM pat_movimenti p JOIN pat_metodi m ON m.id=p.metodo_id "
        "WHERE COALESCE(p.origine, 'manuale') <> 'manuale' GROUP BY m.nome")}
    for metodo, al in _estratti_aggiornati().items():   # estratti controllati fino a quel giorno
        if not ultimi.get(metodo) or str(ultimi[metodo])[:10] < al:
            ultimi[metodo] = al
    foto = {r["nome"]: r["al"] for r in db.leggi(
        "SELECT i.nome, MAX(v.data) AS al FROM pat_valori v JOIN pat_istituti i ON i.id=v.istituto_id GROUP BY i.nome")}
    oggi = date.today()
    dove = _dove_personalizzato()
    out = []
    for cosa, file_, scarica, carica, ogni, fonte in PROMEMORIA:
        if fonte == "posizioni":
            al = posizioni.ultima_data()
        elif fonte == "rend_fineco":
            r = db.leggi("SELECT MAX(al) AS al FROM pat_rend_fineco")
            al = r[0]["al"] if r else None
        elif fonte == "rend_mb":
            r = db.leggi("SELECT MAX(data) AS al FROM pat_mb_rendiconti")
            al = r[0]["al"] if r else None
        elif fonte == "contributi":
            r = db.leggi("SELECT MAX(data) AS al FROM pat_contributi")
            al = r[0]["al"] if r else None
        elif isinstance(fonte, tuple) and fonte[0] == "foto":
            al = foto.get(fonte[1])
        elif fonte:
            date_ = [ultimi[m] for m in fonte if ultimi.get(m)]
            al = min(date_) if date_ else None      # più fonti: conta la meno aggiornata
        else:
            al = "n/a"
        if al == "n/a":
            stato = "evento"
        elif not al:
            stato = "mai"
        else:
            giorni = (oggi - pd.to_datetime(al).date()).days
            limite = LIMITI.get(ogni, 40)
            stato = "ok" if giorni <= limite else ("vecchio" if giorni <= 2 * limite else "fermo")
        out.append({"cosa": cosa, "file": file_, "scarica": dove.get(cosa, scarica), "carica": carica,
                    "ogni": ogni, "al": None if al in (None, "n/a") else pd.to_datetime(al).date(), "stato": stato})
    return out


def _fine_anno(foto: dict, oggi: date) -> tuple[int, list, list] | None:
    """Nel periodo di fine anno: (anno, banche mensili con la fotografia, banche senza)."""
    if not ((oggi.month == 12 and oggi.day >= 15) or (oggi.month == 1 and oggi.day <= 20)):
        return None
    anno = oggi.year if oggi.month == 12 else oggi.year - 1
    da, a = date(anno, 12, 28), date(anno + 1, 1, 10)
    # banche da aggiornare ogni mese (lista 📋); polizze e fondi pensione hanno estratti trimestrali/annuali
    mensili = {f[1] for *_, ogni, f in PROMEMORIA if ogni == "mese" and isinstance(f, tuple) and f[0] == "foto"}
    fatte = sorted(k for k, d in foto.items() if k in mensili and da <= d <= a)
    mancano = sorted(k for k, d in foto.items() if k in mensili and not (da <= d <= a))
    return anno, fatte, mancano


def controlli_dati(banner: bool = False) -> list[str]:
    """Incoerenze che rendono i numeri non aggiornati o non confrontabili (oltre ai caricamenti scaduti).
    banner=True: solo quelle da segnalare in cima alla pagina (non la fotografia di fine anno, che è nella lista)."""
    avvisi, oggi = [], date.today()
    foto = {r["nome"]: pd.to_datetime(r["al"]).date() for r in db.leggi(
        "SELECT i.nome, MAX(v.data) AS al FROM pat_valori v JOIN pat_istituti i ON i.id=v.istituto_id "
        "WHERE i.attivo=1 GROUP BY i.nome")}
    fine_anno = _fine_anno(foto, oggi)
    in_attesa = set(fine_anno[2]) if fine_anno else set()   # già segnalate come «fotografia di fine anno»
    recenti = {k: d for k, d in foto.items() if (oggi - d).days <= 400 and k not in in_attesa}
    if len(recenti) > 1:
        piu_recente = max(recenti.values())
        indietro = [f"{k} ({d:%d/%m})" for k, d in sorted(recenti.items(), key=lambda x: x[1])
                    if (piu_recente - d).days > 20]
        if indietro:
            avvisi.append("📸 **Fotografie del patrimonio non allineate**: " + ", ".join(indietro) + f" sono più "
                          f"vecchie di 20 giorni rispetto all'ultima ({piu_recente:%d/%m}). Flussi e rendimenti le "
                          "confrontano con movimenti più recenti: aggiornale.")
    pos = {r["istituto"]: pd.to_datetime(r["d"]).date() for r in db.leggi(
        "SELECT istituto, MAX(data) AS d FROM pat_posizioni GROUP BY istituto")}
    for ist, d in pos.items():
        if ist in foto and abs((foto[ist] - d).days) > 10:
            avvisi.append(f"🔎 **{ist}**: dettaglio titoli del {d:%d/%m/%Y} e patrimonio del {foto[ist]:%d/%m/%Y}. "
                          "Caricali lo stesso giorno, così valori e guadagni coincidono.")
    try:
        senza = posizioni.da_patrimonio(set(pos))
        n = int(senza["valore_carico"].isna().sum()) if not senza.empty else 0
        if n:
            avvisi.append(f"✏️ **{n} prodotti senza «versato»** (polizze, fondi pensione…): il loro guadagno non è "
                          "calcolato. Completa in 🔄 Flussi e rendimenti → 🔎 Dettaglio per prodotto.")
    except Exception:
        pass
    anima = db.leggi("""SELECT MAX(v.data) AS d FROM pat_valori v JOIN pat_istituti i ON i.id=v.istituto_id
                        WHERE i.nome=? AND v.origine LIKE 'file%'""", (patrimonio.ISTITUTO_ANIMA,))
    if anima and anima[0]["d"] and (oggi - pd.to_datetime(anima[0]["d"]).date()).days > 430:
        avvisi.append("🏢 **Arti & Mestieri**: carica l'estratto conto annuale (PDF): aggiorna valore e versato.")
    if fine_anno and fine_anno[2] and not banner:
        anno, fatte, mancano = fine_anno
        avvisi.append(f"🎆 **Fotografia di fine anno**: " + (f"fatta per {', '.join(fatte)}; " if fatte else "")
                      + f"manca ancora per {', '.join(mancano)}. Caricala appena disponibile, entro il "
                      f"10/01/{anno + 1}: è il punto di partenza per i rendimenti del {anno + 1}.")
    return avvisi


def _vai_import() -> None:
    st.session_state["pat_sezione"] = "📥 Importa / Esporta"


def banner_promemoria() -> None:
    """Riquadro in cima alla pagina: cosa caricare e cosa sistemare."""
    stati = _stato_promemoria()
    da_fare = [r for r in stati if r["stato"] in ("vecchio", "fermo", "mai")]
    avvisi = controlli_dati(banner=True)
    if not da_fare and not avvisi:
        return
    righe = [f"{'🔴' if r['stato'] in ('fermo', 'mai') else '🟠'} {r['cosa']}"
             + (f" (fermo al {r['al']:%d/%m})" if r["al"] else " (mai caricato)") for r in da_fare]
    titoli = [re.search(r"\*\*(.+?)\*\*", a)[1] if re.search(r"\*\*(.+?)\*\*", a) else a[:40] for a in avvisi]
    parti = []
    if da_fare:
        parti.append(f"**{len(da_fare)} da caricare**: " + " · ".join(righe[:5]) + (" …" if len(righe) > 5 else ""))
    if avvisi:
        parti.append(f"**{len(avvisi)} da sistemare**: " + " · ".join(titoli[:4]) + (" …" if len(titoli) > 4 else ""))
    c = st.columns([6, 1])
    c[0].warning("📋 " + " — ".join(parti))
    c[1].button("📋 Apri la lista", on_click=_vai_import, key="pat_banner_vai", width="stretch")


def _promemoria() -> None:
    """Lista dei file da caricare periodicamente, con da dove prenderli e la data dell'ultimo dato presente."""
    stati = _stato_promemoria()
    pallini = {"ok": "🟢", "vecchio": "🟠", "fermo": "🔴", "mai": "⚪", "evento": "🔔"}
    st.markdown("### 📋 Cosa caricare per avere il quadro aggiornato")
    avvisi = controlli_dati()
    for a in avvisi:
        st.warning(a)
    righe = ["| | Cosa | Quale file | Dove lo scarichi | Dove caricarlo | Ogni | Dati fino al |",
             "|---|---|---|---|---|---|---|"]
    ordine = {"mai": 0, "fermo": 1, "vecchio": 2, "ok": 3, "evento": 4}
    for r in sorted(stati, key=lambda r: ordine[r["stato"]]):
        righe.append(f"| {pallini[r['stato']]} | **{r['cosa']}** | {r['file']} | {r['scarica']} | {r['carica']} | "
                     f"{r['ogni']} | {r['al']:%d/%m/%Y} |" if r["al"] else
                     f"| {pallini[r['stato']]} | **{r['cosa']}** | {r['file']} | {r['scarica']} | {r['carica']} | "
                     f"{r['ogni']} | {'—' if r['stato'] == 'evento' else 'mai'} |")
    st.markdown("\n".join(righe))
    st.caption("🟢 aggiornato · 🟠 da aggiornare · 🔴 fermo da tempo · ⚪ mai caricato · 🔔 quando arriva il documento. "
               "Ricaricare file che si sovrappongono a quelli già caricati è sicuro: i dati già presenti vengono "
               "saltati o sostituiti. Tutto il resto (rendimenti, guadagni per prodotto, versamenti nei fondi "
               "pensione e nelle polizze) si aggiorna da solo da questi caricamenti. Dopo i caricamenti del mese: in "
               "📅 Spese mensili collega i rimborsi alle spese.")
    with st.expander("✏️ Correggi «Dove lo scarichi» (se il percorso sul sito è diverso)"):
        import json
        tab = pd.DataFrame([{"Cosa": r["cosa"], "Dove lo scarichi": r["scarica"]} for r in stati])
        ed = st.data_editor(tab, hide_index=True, width="stretch", disabled=["Cosa"], key="prom_dove")
        if st.button("💾 Salva", key="prom_dove_ok"):
            default = {p[0]: p[2] for p in PROMEMORIA}
            nuovi = {r["Cosa"]: r["Dove lo scarichi"] for _, r in ed.iterrows()
                     if r["Dove lo scarichi"] and r["Dove lo scarichi"] != default.get(r["Cosa"])}
            db.esegui("INSERT OR REPLACE INTO app_meta (chiave, valore) VALUES ('promemoria_dove', ?)",
                      (json.dumps(nuovi, ensure_ascii=False),))
            st.rerun()


def sezione_import_export(df: pd.DataFrame) -> None:
    _promemoria()
    st.divider()
    st.markdown("##### 📥 Importa movimenti da Excel")
    st.caption("Puoi caricare:\n"
               "- l'**export dei movimenti del conto Fineco** (.xlsx): vengono importate solo le **entrate**. Di "
               "solito non serve: caricando lo stesso file in 🔍 **Controllo estratti** entrano in una volta sola "
               "entrate, spese, carta di credito e titoli;\n"
               "- i **movimenti del dossier titoli Fineco** (*Lista_Titoli.xlsx*), solo per i periodi non coperti "
               "dall'export del conto: acquisti di titoli, ETF e fondi "
               "(anche i piani di accumulo) diventano **Investimenti**, vendite e rimborsi **Disinvestimenti**; il "
               "portafoglio remunerato e i proventi reinvestiti non vengono importati;\n"
               "- un **Excel tuo** con le colonne **Data, Descrizione, Importo, Metodo** (facoltative **Categoria** "
               "e **Note**).\n\n"
               "I movimenti già presenti (stessa data, descrizione, importo e conto) vengono saltati: puoi "
               "reimportare file che si sovrappongono senza creare doppioni.")
    v = st.session_state.get("pie_v", 0)
    file = st.file_uploader("File Excel", type=["xlsx", "xls"], key=f"pie_file_{v}")
    if file:
        info = {}
        try:
            if banche.e_fineco_dossier(file):
                nuovi, info = banche.leggi_fineco_dossier(file)
            elif banche.e_fineco_movimenti(file):
                nuovi, info = banche.leggi_fineco_movimenti(file)
            else:
                file.seek(0)
                nuovi = leggi_file_movimenti(file)
        except Exception as e:
            st.error(f"Non riesco a leggere il file: {e}")
            return
        if nuovi.empty:
            st.warning("Nel file non ho trovato movimenti da importare.")
            return
        testo = (f"Letti **{len(nuovi)}** movimenti dal {nuovi['data'].min():%d/%m/%Y} "
                 f"al {nuovi['data'].max():%d/%m/%Y}")
        if info.get("dossier"):
            testo = f"**{info['banca']}** · " + testo.replace("movimenti", "operazioni")
            st.caption(f"Ignorate {info['ignorati']} righe che non sono movimenti di denaro: portafoglio remunerato "
                       "(prestito titoli, acquisto e vendita uguali nello stesso giorno) e proventi reinvestiti nei "
                       "fondi.")
        elif info.get("banca"):
            testo = f"**{info['banca']}** · " + testo.replace("movimenti", "entrate") + \
                    f" · totale {_euro(nuovi['importo'].sum())}"
        st.success(testo)
        if info.get("uscite_ignorate") and not info.get("dossier"):
            st.caption(f"Le {info['uscite_ignorate']} uscite del file non vengono importate: serviranno al "
                       "controllo incrociato con le spese che hai già registrato (in preparazione).")
        if info.get("banca"):
            riep = nuovi.groupby("categoria")["importo"].agg(["count", "sum"]).sort_values("sum", ascending=False)
            st.markdown(" · ".join(f"{c}: **{_euro(r['sum'])}** ({int(r['count'])})" for c, r in riep.iterrows()))
        doppi = possibili_doppioni(nuovi)
        nuovi.insert(0, "importa", [d is None for d in doppi])
        nuovi["gia_presente"] = [d or "" for d in doppi]
        n_doppi = sum(d is not None for d in doppi)
        if n_doppi:
            st.warning(f"⚠️ **{n_doppi} movimenti sembrano già presenti** (stesso importo, data entro "
                       f"{GIORNI_DOPPIONE} giorni, anche con descrizione o metodo diversi): li ho tolti dalla "
                       "selezione. Se invece sono davvero nuovi, spunta la casella ⬆️.")
        st.caption("Controlla le categorie proposte: puoi cambiarle qui prima di importare.")
        tutte = [c["nome"] for c in _categorie(False)]
        nuovi = st.data_editor(
            nuovi, hide_index=True, width="stretch", height=320, key=f"pie_prev_{v}",
            disabled=["data", "metodo", "gia_presente", "verso"],
            column_config={"importa": st.column_config.CheckboxColumn("⬆️", width="small"),
                           "gia_presente": st.column_config.TextColumn("⚠️ Già presente?", width="medium"),
                           "verso": st.column_config.TextColumn("Verso", width="small"),
                           "data": st.column_config.DateColumn("Data", format="DD/MM/YYYY"),
                           "descrizione": st.column_config.TextColumn("Descrizione", width="large"),
                           "importo": st.column_config.NumberColumn("Importo €", format="localized", step=0.01),
                           "metodo": "Conto / metodo",
                           "categoria": st.column_config.SelectboxColumn("Categoria", options=tutte, required=True),
                           "note": "Note"})
        nuovi = nuovi[nuovi["importa"]].drop(columns=["importa", "gia_presente"])
        if st.button(f"⬆️ Importa {len(nuovi)} movimenti", type="primary", disabled=nuovi.empty):
            db.backup(f"prima_import_spese_{datetime.now():%Y%m%d_%H%M}.db")
            with db.connessione() as conn:
                for nome in set(nuovi["metodo"]) - set(_ids("pat_metodi")):
                    tipo = "Conto" if nome.lower().startswith("conto") else "Altro"
                    conn.execute("INSERT OR IGNORE INTO pat_metodi (nome, tipo, ordine, attivo) VALUES (?,?,50,1)",
                                 (nome, tipo))
            n, saltati = importa_movimenti(nuovi, "estratto " + info["banca"] if info.get("banca") else "import")
            _flash(f"Importati {n} movimenti" + (f" ({saltati} già presenti, saltati)" if saltati else "") + ".", "📥")
            st.session_state["pie_v"] = v + 1
            st.rerun()
    st.divider()
    _sezione_fasi()
    st.divider()
    _sezione_ricevute()
    st.divider()
    _sezione_collegamenti_file()
    st.divider()
    _sezione_contributi()
    st.divider()
    _importazioni()
    st.divider()
    st.markdown("##### 📤 Esporta tutti i movimenti")
    if df.empty:
        st.caption("Nessun movimento da esportare.")
    else:
        st.download_button("Scarica Excel", esporta_excel(df), f"Movimenti_{date.today():%Y%m%d}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ==========================================================================
# Sezione: controllo incrociato con gli estratti
# ==========================================================================
def _riga_app(r) -> str:
    return f"{r['data']:%d/%m} {r['descrizione']} · {_euro(r['importo'])} ({r['metodo']})"


def sezione_controllo(df: pd.DataFrame) -> None:
    st.caption("Carica gli estratti scaricati dalla banca: **Fineco** (report estratto conto .xlsx creato "
               "flaggando «Trading» e «Carta di credito»: contiene entrate, uscite, spese della carta e compravendite "
               "di titoli), **conto Mediobanca** (lista movimenti, .csv), **K&H** "
               "(számlatörténet .xls di ogni conto: euro, fiorini, conti titoli — i fiorini sono convertiti al cambio "
               "BCE del giorno), **Wise** (transaction-history .csv). "
               "Puoi caricarne tanti insieme. L'app li confronta con i movimenti già registrati (stesso importo, "
               "data entro una settimana) e ti mostra cosa manca. Giroconti tra i tuoi conti e saldo mensile della carta "
               "non vengono contati.")
    v = st.session_state.get("pc_v", 0)
    w = f"{v}_{st.session_state.get('pc_w', 0)}"   # tabelle: si azzerano dopo «Applica», i file restano caricati
    files = st.file_uploader("Estratti", type=["xlsx", "xls", "csv"], accept_multiple_files=True,
                             key=f"pc_files_{v}")
    if not files:
        return
    with st.spinner("Leggo gli estratti e li confronto con i movimenti registrati…"):
        banca, ignoti = controllo.leggi_estratti(files)
    if ignoti:
        st.warning("File non riconosciuti: " + ", ".join(ignoti))
    if not banca:
        return
    ris = controllo.abbina(banca, df)
    if not ris["periodo"]:
        st.info("Negli estratti ci sono solo giroconti o movimenti annullati.")
        return
    ini, fin = ris["periodo"]
    fonti = sorted({m.fonte for m in banca})
    c1, c2 = st.columns([3, 1])
    # di solito gli estratti si scaricano il giorno dopo: di partenza propongo ieri (o l'ultimo movimento)
    proposta = min(date.today(), max(fin, date.today() - timedelta(days=1)))
    aggiornati = c2.date_input("Estratti aggiornati fino al", value=proposta, max_value=date.today(),
                               min_value=fin, format="DD/MM/YYYY", key=f"pc_al_{v}",
                               help="Il giorno fino al quale gli estratti sono completi (di solito ieri): vale anche "
                                    "se negli ultimi giorni non ci sono stati movimenti. Serve alla lista 📋 per sapere "
                                    "fin quando i dati sono aggiornati. Puoi sceglierne uno qualsiasi dall'ultimo "
                                    "movimento a oggi.")
    c1.markdown(f"**{', '.join(fonti)}** · aggiornati al **{aggiornati:%d/%m/%Y}**  \n"
                f"movimenti dal {ini:%d/%m/%Y} al {fin:%d/%m/%Y}")
    _segna_estratti_aggiornati({m.metodo for m in banca}, max(aggiornati, fin))
    c = st.columns(4)
    c[0].metric("✅ Abbinati", len(ris["abbinati"]) + len(ris["differenze"]))
    c[1].metric("➕ Da aggiungere", len(ris["mancanti"]),
                _euro(sum(m.importo for m in ris["mancanti"])) if ris["mancanti"] else None, delta_color="off")
    c[2].metric("❓ Solo nell'app", len(ris["solo_app"]),
                _euro(ris["solo_app"]["importo"].sum()) if len(ris["solo_app"]) else None, delta_color="off")
    c[3].metric("⏭️ Non conteggiati", len(ris["esclusi"]), help="Giroconti, saldo della carta, addebiti stornati")
    # i movimenti abbinati prendono la banca dell'estratto (un «Bonifico» può essere Fineco o K&H)
    da_segnare = [(controllo.banca_di(m.fonte), int(r["id"])) for m, r in ris["abbinati"] + ris["differenze"]
                  if controllo.banca_di(m.fonte) and not (isinstance(r.get("banca"), str) and r.get("banca"))]
    if da_segnare:
        db.esegui_molti("UPDATE pat_movimenti SET banca=? WHERE id=? AND banca IS NULL", da_segnare)
    # giroconti tra i tuoi conti: sono un dato di fatto, si registrano subito (non cambiano nessun totale)
    gir, _ = controllo.giroconti(banca, df)
    if gir:
        da = pd.DataFrame(gir).assign(note="Giroconto dal controllo incrociato")
        da["data"] = pd.to_datetime(da["data"]).dt.date
        n, _ = importa_movimenti(da[["data", "descrizione", "importo", "metodo", "categoria", "note", "verso",
                                     "banca"]], "controllo estratti")
        if n:
            st.info(f"🔁 Registrati {'1 giroconto' if n == 1 else f'{n} giroconti'} tra i tuoi conti "
                    "(non cambiano spese ed entrate: servono al confronto banca per banca).")
    if not ris["mancanti"] and not len(ris["solo_app"]):
        st.success(f"Tutto allineato: nell'app ci sono già tutti i movimenti degli estratti, non c'è niente da "
                   f"importare. Ho registrato che i dati sono aggiornati al {max(aggiornati, fin):%d/%m/%Y}.")

    if ris["mancanti"]:
        st.markdown("##### ➕ Negli estratti ma non nell'app")
        st.caption("Spunta quelli da aggiungere e controlla descrizione e categoria. Il **verso** dice se il denaro è "
                   "uscito o entrato: un'entrata in una categoria di spesa (es. sconto sul canone → Commissioni, "
                   "rimborso FASI → Salute) riduce quella spesa; una ritenuta su dividendi o cedole (→ Rendite "
                   "finanziarie) riduce la rendita.")
        cats = [x["nome"] for x in _categorie(False)]
        righe = []
        for m in ris["mancanti"]:
            entrata = m.importo < 0
            cat = m.categoria or regole.categoria_rettifica(m.descrizione or m.testo, entrata) \
                or suggerisci_categoria(m.descrizione) or "Altro"
            if entrata and not m.categoria and cat not in ("Rendite finanziarie", "Stipendio", "Altre entrate",
                                                           "Disinvestimenti", "Commissioni bancarie",
                                                           "Salute e benessere"):
                cat = "Rimborsi"
            righe.append({"aggiungi": True, "data": m.data, "descrizione": m.descrizione or m.testo[:70].upper(),
                          "verso": "⬅️ entrata" if entrata else "➡️ uscita",
                          "importo": round(abs(m.importo), 2), "metodo": m.metodo, "categoria": cat,
                          "da_banca": m.testo[:120], "banca": controllo.banca_di(m.fonte)})
        # niente controllo doppioni qui: l'abbinamento uno-a-uno ha già escluso i movimenti presenti
        righe = pd.DataFrame(righe)
        tab = st.data_editor(righe, hide_index=True, width="stretch", key=f"pc_tab_{w}",
                             disabled=["data", "da_banca", "verso"],
                             column_order=["aggiungi", "data", "descrizione", "verso", "importo", "metodo",
                                           "categoria", "da_banca"],
                             column_config={
                                 "aggiungi": st.column_config.CheckboxColumn("➕", width="small"),
                                 "data": st.column_config.DateColumn("Data", format="DD/MM/YYYY"),
                                 "descrizione": st.column_config.TextColumn("Descrizione", width="medium"),
                                 "verso": st.column_config.TextColumn("Verso", width="small"),
                                 "importo": st.column_config.NumberColumn("Importo €", format="localized", step=0.01),
                                 "metodo": st.column_config.SelectboxColumn(
                                     "Metodo", options=[x["nome"] for x in _metodi(False)] + ["Conto Mediobanca"]),
                                 "categoria": st.column_config.SelectboxColumn("Categoria", options=cats),
                                 "da_banca": st.column_config.TextColumn("Testo della banca", width="medium")})
        scelti = tab[tab["aggiungi"]]
    else:
        scelti = pd.DataFrame()

    if ris["differenze"]:
        with st.expander(f"⚖️ Abbinati con una piccola differenza d'importo ({len(ris['differenze'])})",
                         expanded=True):
            st.caption("Di solito spese pagate in un'altra valuta (il cambio della banca e le commissioni differiscono "
                       "da quello BCE) o importi arrotondati. Spunta **Allinea** per correggere l'importo nell'app con "
                       "quello addebitato: le spese che avevi inserito in valuta sono già spuntate.")
            tipi = _mappa_tipi()
            righe_d = []
            for m, r in ris["differenze"]:
                in_val = isinstance(r.get("valuta"), str) and r.get("valuta") not in ("", "EUR")
                righe_d.append({"allinea": in_val, "Data": m.data.strftime("%d/%m/%Y"), "Estratto": m.testo[:60],
                                "Importo estratto": m.importo, "Nell'app": _riga_app(r),
                                "Pagato in": (f"{r['importo_valuta']:,.2f} {r['valuta']}".replace(",", "X")
                                              .replace(".", ",").replace("X", ".") if in_val else ""),
                                "Differenza": round(m.importo - r["importo"] * segno_categoria(r["categoria"], tipi), 2),
                                "_id": int(r["id"]), "_nuovo": round(m.importo * segno_categoria(r["categoria"], tipi), 2),
                                "_vecchio": float(r["importo"])})
            tab_d = pd.DataFrame(righe_d)
            ed_d = st.data_editor(tab_d.drop(columns=["_id", "_nuovo", "_vecchio"]), hide_index=True, width="stretch",
                                  disabled=[k for k in tab_d.columns if k != "allinea"], key=f"pc_diff_{w}",
                                  column_config={"allinea": st.column_config.CheckboxColumn("Allinea", width="small"),
                                                 "Importo estratto": st.column_config.NumberColumn(
                                                     "Importo estratto", format="localized", step=0.01),
                                                 "Differenza": st.column_config.NumberColumn(
                                                     "Differenza", format="localized", step=0.01)})
            scelte = tab_d[ed_d["allinea"].values]
            if st.button(f"⚖️ Allinea {len(scelte)} importi all'estratto", disabled=scelte.empty,
                         key=f"pc_allinea_{w}"):
                db.backup(f"prima_allineamento_{datetime.now():%Y%m%d_%H%M}.db")
                with db.connessione() as conn:
                    for _, r in scelte.iterrows():
                        nota = f"Importo allineato all'estratto (prima {_euro(r['_vecchio'])})"
                        conn.execute("""UPDATE pat_movimenti SET importo=?, note = CASE WHEN note IS NULL OR note=''
                                        THEN ? ELSE note || ' · ' || ? END WHERE id=?""",
                                     (r["_nuovo"], nota, nota, int(r["_id"])))
                _flash(f"Importi allineati all'estratto: {len(scelte)}", "⚖️")
                st.rerun()

    if len(ris["solo_app"]):
        with st.expander(f"❓ Nell'app ma non negli estratti ({len(ris['solo_app'])})", expanded=True):
            st.caption("Movimenti registrati con " + ", ".join(sorted(ris["metodi"])) +
                       " nel periodo, che negli estratti non trovo. Controlla importo, data o metodo di pagamento: "
                       "potrebbero essere stati pagati con un'altra carta o essere un errore di battitura.")
            st.caption("Spunta **🗑️** per eliminare un movimento (es. un doppione o la quota già coperta da una "
                       "spesa intera), oppure cambia il **metodo** se l'hai pagato in un altro modo (es. Contanti): "
                       "poi premi **✅ Applica** qui sotto, insieme ai movimenti da aggiungere.")
            solo = ris["solo_app"][["id", "data", "descrizione", "importo", "metodo", "categoria"]].copy()
            solo.insert(0, "elimina", False)
            solo["data"] = solo["data"].dt.date
            ed_solo = st.data_editor(
                solo, hide_index=True, width="stretch", key=f"pc_solo_{w}",
                disabled=["data", "descrizione", "importo", "categoria"],
                column_config={"id": None,
                               "elimina": st.column_config.CheckboxColumn("🗑️", width="small"),
                               "data": st.column_config.DateColumn("Data", format="DD/MM/YYYY"),
                               "descrizione": st.column_config.TextColumn("Descrizione", width="large"),
                               "importo": st.column_config.NumberColumn("Importo €", format="localized"),
                               "metodo": st.column_config.SelectboxColumn(
                                   "Metodo", options=[x["nome"] for x in _metodi(False)]),
                               "categoria": st.column_config.TextColumn("Categoria")})
            da_eliminare = ed_solo[ed_solo["elimina"]]["id"].astype(int).tolist()
            cambi_metodo = [(m, int(i)) for i, m, prima, el in zip(ed_solo["id"], ed_solo["metodo"], solo["metodo"],
                                                                     ed_solo["elimina"]) if m != prima and not el]
    else:
        da_eliminare, cambi_metodo = [], []

    # un solo pulsante per tutte le correzioni: aggiunge, elimina e cambia metodo insieme
    n_agg = len(scelti)
    if n_agg or da_eliminare or cambi_metodo:
        parti = ([f"aggiungi {n_agg}"] if n_agg else []) + ([f"elimina {len(da_eliminare)}"] if da_eliminare else []) \
            + ([f"cambia metodo a {len(cambi_metodo)}"] if cambi_metodo else [])
        if st.button("✅ Applica: " + " · ".join(parti), type="primary", key=f"pc_applica_{w}"):
            db.backup(f"prima_controllo_{datetime.now():%Y%m%d_%H%M}.db")
            n = 0
            if n_agg:
                with db.connessione() as conn:
                    for nome in set(scelti["metodo"]) - set(_ids("pat_metodi")):
                        conn.execute("INSERT OR IGNORE INTO pat_metodi (nome, tipo, ordine, attivo) VALUES (?,?,50,1)",
                                     (nome, "Conto" if nome.lower().startswith("conto") else "Altro"))
                da_importare = scelti.assign(
                    note="Aggiunto dal controllo incrociato",
                    verso=scelti["verso"].map(lambda x: "entrata" if "entrata" in x else "uscita"))[
                    ["data", "descrizione", "importo", "metodo", "categoria", "note", "verso", "banca"]]
                n, _ = importa_movimenti(da_importare, "controllo estratti", salta_uguali=False)
            mid = _ids("pat_metodi")
            with db.connessione() as conn:
                for i in da_eliminare:
                    conn.execute("DELETE FROM pat_movimenti WHERE id=?", (i,))
                for metodo, i in cambi_metodo:
                    conn.execute("UPDATE pat_movimenti SET metodo_id=?, banca=NULL WHERE id=?", (mid.get(metodo), i))
            fatto = ([f"aggiunti {n}"] if n_agg else []) + ([f"eliminati {len(da_eliminare)}"] if da_eliminare
                                                           else []) + \
                ([f"metodo cambiato a {len(cambi_metodo)}"] if cambi_metodo else [])
            _flash("Movimenti " + ", ".join(fatto) + ". Il confronto qui sotto è aggiornato.", "✅")
            st.session_state["pc_w"] = st.session_state.get("pc_w", 0) + 1
            st.rerun()

    with st.expander(f"✅ Abbinati ({len(ris['abbinati'])})"):
        st.dataframe(pd.DataFrame([{"Data": m.data.strftime("%d/%m/%Y"), "Estratto": m.testo[:60],
                                    "Importo": _euro(m.importo), "Nell'app": _riga_app(r)}
                                   for m, r in ris["abbinati"]]), hide_index=True, width="stretch")
    if ris["esclusi"]:
        with st.expander(f"⏭️ Non conteggiati ({len(ris['esclusi'])})"):
            st.dataframe(pd.DataFrame([{"Data": m.data.strftime("%d/%m/%Y"), "Estratto": m.testo[:70],
                                        "Importo": _euro(m.importo), "Motivo": m.escluso}
                                       for m in ris["esclusi"]]), hide_index=True, width="stretch")


# ==========================================================================
# Contesto per l'Assistente AI
# ==========================================================================
def contesto_ai() -> str:
    try:
        df = movimenti_df()
    except Exception:
        return ""
    righe = ["# GESTIONE PATRIMONIALE E SPESE", patrimonio.contesto_ai()]
    if df.empty:
        return "\n".join(righe)
    righe += ["## Spese annue (correnti + tasse)"]
    for _, r in spese_annue(df).iterrows():
        righe.append(f"{int(r['Anno'])}: totale {_euro(r['Totale'])}, media mensile {_euro(r['Media mese'])} "
                     f"({int(r['Mesi'])} mesi)")
    anno = date.today().year
    d = df[(df["anno"] == anno) & (df["tipo"] != "Entrata")]
    righe.append(f"## {anno} per categoria")
    for cat, v in d.groupby("categoria")["importo"].sum().sort_values(ascending=False).items():
        righe.append(f"{cat}: {_euro(v)}")
    righe.append("## Ultimi 40 movimenti")
    for r in df.head(40).itertuples():
        righe.append(f"{r.data:%d/%m/%Y} {r.descrizione} {_euro(r.importo)} [{r.categoria}, {r.metodo}]")
    return "\n".join(righe)


# ==========================================================================
# Entry point
# ==========================================================================
SEZIONI = ["➕ Nuovo movimento", "📅 Spese mensili", "📋 Movimenti", "📊 Riepilogo mensile", "📈 Spese annue",
           "🗓️ Spese dell'anno mese per mese", "💎 Investimenti e assicurazioni", "💰 Entrate",
           "⚖️ Bilancio entrate-uscite", "🔄 Flussi e rendimenti", "🏦 Patrimonio", "🔍 Controllo estratti", "⚙️ Categorie e metodi",
           "📥 Importa / Esporta"]


def render():
    with db.connessione() as conn:  # crea le tabelle anche se l'app non è stata riavviata
        init_db(conn)
    _migrazioni()
    _mostra_flash()
    st.title("💼 Gestione Patrimoniale e Spese")
    df = movimenti_df()
    dfa = per_competenza(df)     # rimborsi collegati alle spese: contano nel mese della spesa
    if not df.empty:
        _kpi(dfa)
    banner_promemoria()
    if st.session_state.get("pat_sezione") not in (None, *SEZIONI):
        st.session_state.pop("pat_sezione")       # sezione rinominata in un aggiornamento
    sezione = st.radio("Sezione", SEZIONI, horizontal=True, key="pat_sezione", label_visibility="collapsed")
    st.divider()
    pagine = {
        "➕ Nuovo movimento": sezione_nuovo,
        "📅 Spese mensili": lambda: sezione_mese(dfa),
        "📋 Movimenti": lambda: sezione_movimenti(df),
        "📊 Riepilogo mensile": lambda: sezione_riepilogo(dfa),
        "📈 Spese annue": lambda: sezione_annue(dfa),
        "🗓️ Spese dell'anno mese per mese": lambda: sezione_mesi_anno(dfa),
        "💎 Investimenti e assicurazioni": lambda: sezione_inv_ass(dfa),
        "💰 Entrate": lambda: sezione_entrate(dfa),
        "⚖️ Bilancio entrate-uscite": lambda: sezione_bilancio(dfa),
        "🔄 Flussi e rendimenti": lambda: sezione_flussi(dfa),
        "🏦 Patrimonio": patrimonio.sezione_patrimonio,
        "🔍 Controllo estratti": lambda: sezione_controllo(df),
        "⚙️ Categorie e metodi": sezione_impostazioni,
        "📥 Importa / Esporta": lambda: sezione_import_export(df),
    }
    pagine[sezione]()
