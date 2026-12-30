"""
Modulo 1 - Cantina Vini
=======================
- Import/Export Excel con i fogli "Disponibili" e "Consumati" compatibili con il
  file esistente; ogni riga con N° bottiglie > 1 diventa N bottiglie fisiche.
  Colonne facoltative in coda: "Tipologia" e "Posizione" (es. "Cantina Marco › Ripiano 7 › 2;
  Cantina Marco › Ripiano 7 › 4"); foglio facoltativo "Struttura cantina" con cantinette e ripiani.
- Ripiani "Testa-coda": posti dispari = fondo verso di te, posti pari = collo.
- Bottiglie senza posto = Zona di stoccaggio (in cantina, senza posto numerato)
  oppure Fuori cantina / da posizionare (colonna fuori_cantina = 1).
- Cantina fisica: cantinette/scaffalature -> ripiani -> slot (Standard/Magnum).
- Mappa interattiva: assegna, sposta, apri scheda, stappa (-> storico Consumati).
- Cruscotto con KPI, ricerca e filtri.

Convenzione prezzi: "Prezzo" è il prezzo di acquisto della singola bottiglia.
"""
from __future__ import annotations

import html
import io
import math
import re
import sqlite3
import unicodedata
import urllib.parse
import uuid
from datetime import date, datetime

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from pathlib import Path

import database as db

from . import _vini_etichette as et
from . import _vini_fasi as fv
from . import _vini_valori as vm

MODULE_INFO = {
    "titolo": "Cantina Vini",
    "icona": "🍷",
    "ordine": 90,
    "categorie_documenti": ["Vini - fatture e schede"],
}

# ==========================================================================
# Schema
# ==========================================================================
SCHEMA = """
CREATE TABLE IF NOT EXISTS vini_contenitori (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    nome        TEXT NOT NULL UNIQUE,
    descrizione TEXT DEFAULT '',
    ordine      INTEGER DEFAULT 0,
    creato_il   TEXT DEFAULT (datetime('now','localtime'))
);

CREATE TABLE IF NOT EXISTS vini_ripiani (
    id             INTEGER PRIMARY KEY AUTOINCREMENT,
    contenitore_id INTEGER NOT NULL REFERENCES vini_contenitori(id) ON DELETE CASCADE,
    posizione      INTEGER NOT NULL,
    nome           TEXT DEFAULT '',
    num_slot       INTEGER NOT NULL CHECK (num_slot > 0),
    tipo_formato   TEXT NOT NULL DEFAULT 'Standard'
);

-- Una riga = una bottiglia fisica.
CREATE TABLE IF NOT EXISTS vini_bottiglie (
    id            INTEGER PRIMARY KEY AUTOINCREMENT,
    lotto         TEXT,                 -- gruppo di bottiglie nate dalla stessa riga
    indice_lotto  INTEGER DEFAULT 1,    -- bottiglia "i di n"
    totale_lotto  INTEGER DEFAULT 1,
    alto_pregio   INTEGER NOT NULL DEFAULT 0,
    cantina       TEXT NOT NULL DEFAULT '',
    vino          TEXT NOT NULL DEFAULT '',
    annata        TEXT DEFAULT '',      -- '2016', 'S.A.', ...
    data_acquisto TEXT DEFAULT '',      -- ISO 'YYYY-MM-DD' oppure testo ('regalo')
    prezzo        REAL,                 -- prezzo unitario, NULL se ignoto/regalo
    formato       TEXT DEFAULT '',      -- '' = standard, 'Magnum', 'Demi', ...
    litri         REAL DEFAULT 0.75,
    note          TEXT DEFAULT '',
    stato         TEXT NOT NULL DEFAULT 'disponibile'
                  CHECK (stato IN ('disponibile','consumata')),
    ripiano_id    INTEGER REFERENCES vini_ripiani(id) ON DELETE SET NULL,
    slot_num      INTEGER,
    data_consumo  TEXT,
    occasione     TEXT,
    creato_il     TEXT DEFAULT (datetime('now','localtime')),
    UNIQUE (ripiano_id, slot_num)
);
CREATE INDEX IF NOT EXISTS idx_vini_stato ON vini_bottiglie(stato);
CREATE INDEX IF NOT EXISTS idx_vini_ripiano ON vini_bottiglie(ripiano_id);
"""


def _ha_colonna(conn, tabella: str, colonna: str) -> bool:
    return colonna in {r[1] for r in conn.execute(f"PRAGMA table_info({tabella})")}


def init_db(conn):
    conn.executescript(SCHEMA)
    # Migrazioni (aggiunte senza perdere i dati esistenti)
    if not _ha_colonna(conn, "vini_bottiglie", "tipologia"):
        conn.execute("ALTER TABLE vini_bottiglie ADD COLUMN tipologia TEXT DEFAULT ''")
    vm.init_schema(conn)
    if not _ha_colonna(conn, "vini_ripiani", "disposizione"):
        conn.execute("ALTER TABLE vini_ripiani ADD COLUMN disposizione TEXT NOT NULL DEFAULT 'Testa-coda'")
    _migra(conn)


def _migra(conn) -> None:
    """Migrazioni leggere, eseguibili più volte (anche a server già avviato)."""
    if not _ha_colonna(conn, "vini_bottiglie", "fuori_cantina"):
        conn.execute("ALTER TABLE vini_bottiglie ADD COLUMN fuori_cantina INTEGER NOT NULL DEFAULT 0")
    et.init_schema(conn)


# ==========================================================================
# Costanti e parsing
# ==========================================================================
COLONNE_DISPONIBILI = ["Alto pregio", "Cantina", "Vino", "Annata", "Data acquisto",
                       "Prezzo", "N° bottiglie", "Formato", "Lt", "Note",
                       "Tipologia", "Posizione"]          # ultime 2 facoltative
COLONNE_CONSUMATI = ["Cantina", "Vino", "Annata", "Data acquisto", "Prezzo",
                     "N° bottiglie", "Data consumo", "Occasione", "Tipologia"]
COLONNE_STRUTTURA = ["Cantinetta", "Ripiano", "Ordine", "Posti", "Tipo ripiano", "Disposizione"]
FOGLIO_STRUTTURA = "Struttura cantina"

ALIAS = {
    "alto_pregio": {"altopregio", "pregio"},
    "cantina": {"cantina", "produttore", "azienda"},
    "vino": {"vino", "nomevino", "etichetta"},
    "annata": {"annata", "anno", "vendemmia"},
    "data_acquisto": {"dataacquisto", "dataacq"},
    "prezzo": {"prezzo", "prezzoacquisto", "costo"},
    "n_bottiglie": {"nbottiglie", "nbottiglia", "numerobottiglie", "bottiglie",
                    "quantita", "qta", "nbt"},
    "formato": {"formato"},
    "litri": {"lt", "litri", "l", "capacita"},
    "note": {"note", "nota"},
    "data_consumo": {"dataconsumo", "datastappatura"},
    "occasione": {"occasione"},
    "tipologia": {"tipologia", "tipo", "colore", "tipovino"},
    "posizione": {"posizione", "posizioni", "collocazione", "posto"},
}

FORMATI_LITRI = {
    "demi": 0.375, "mezza": 0.375, "mezzabottiglia": 0.375, "split": 0.1875,
    "piccolo": 0.375, "standard": 0.75, "bordolese": 0.75, "magnum": 1.5,
    "doppiomagnum": 3.0, "jeroboam": 3.0, "rehoboam": 4.5, "mathusalem": 6.0,
    "imperiale": 6.0, "salmanazar": 9.0, "balthazar": 12.0, "nabuchodonosor": 15.0,
    "clavelin": 0.62, "jennie": 0.5,
}
FORMATI_UI = [  # (etichetta, testo formato salvato, litri)
    ("Standard (0,75 L)", "", 0.75),
    ("Demi (0,375 L)", "Demi", 0.375),
    ("Magnum (1,5 L)", "Magnum", 1.5),
    ("Jeroboam (3 L)", "Jeroboam", 3.0),
    ("0,5 L", "0,5 L", 0.5),
    ("Altro…", None, None),
]
TIPI_RIPIANO = ["Standard", "Magnum"]
DISPOSIZIONI = ["Testa-coda", "Allineata"]
TIPOLOGIE = ["Rosso", "Bianco", "Bollicine", "Rosato", "Dolce/Passito", "Altro"]
COLORI_TIPOLOGIA = {"Rosso": "#962440", "Bianco": "#E8B94F", "Bollicine": "#D9C27A",
                    "Rosato": "#EE8C70", "Dolce/Passito": "#C27A2C", "Altro": "#9E9E9E"}
_PAROLE_TIPOLOGIA = [  # (tipologia, parole chiave) - prima corrispondenza vince
    ("Bollicine", ["champagne", "franciacorta", "spumante", "brut", "cristal", "krug", "domperignon",
                   "trentodoc", "prosecco", "cremant", "metodoclassico", "pasdose", "satèn",
                   "blancdeblancs", "ferrari", "bollinger", "billecart", "ruinart", "salon"]),
    ("Dolce/Passito", ["passito", "recioto", "sauternes", "vinsanto", "porto", "tokaji", "icewine",
                       "moscatodasti", "vendemmiatardiva", "muffa", "picolit", "ramandolo"]),
    ("Rosato", ["rosato", "rose", "cerasuolo", "chiaretto"]),
    ("Bianco", ["bianco", "blanc", "chardonnay", "sauvignon", "riesling", "vermentino", "soave",
                "verdicchio", "fiano", "greco", "gewurz", "pinotgrigio", "pinotbianco", "malvasia",
                "trebbiano", "timorasso", "chablis", "meursault", "montrachet", "kerner",
                "mullerthurgau", "falanghina", "ribolla", "friulano", "lugana", "gavi", "arneis",
                "pecorino", "grillo", "carricante", "catarratto"]),
]


def indovina_tipologia(cantina: str, vino: str) -> str:
    testo = _norm(f"{cantina} {vino}")
    for tipologia, parole in _PAROLE_TIPOLOGIA:
        if any(_norm(p) in testo for p in parole):
            return tipologia
    return "Rosso"


def _tipologia_valida(v: str) -> str:
    n = _norm(v)
    for t in TIPOLOGIE:
        if _norm(t) == n or (n and _norm(t).startswith(n)):
            return t
    sinonimi = {"spumante": "Bollicine", "champagne": "Bollicine", "bollicina": "Bollicine",
                "rose": "Rosato", "dolce": "Dolce/Passito", "passito": "Dolce/Passito",
                "rossi": "Rosso", "bianchi": "Bianco"}
    return sinonimi.get(n, "Altro" if n else "")


def orientamento(disposizione: str, slot_num: int) -> str:
    if disposizione != "Testa-coda":
        return ""
    return "fondo" if slot_num % 2 == 1 else "collo"

VERI = {"vero", "true", "si", "s", "x", "yes", "y", "1", "ok"}


def _norm(s) -> str:
    s = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode().lower()
    return "".join(ch for ch in s if ch.isalnum())


def _vuoto(v) -> bool:
    if v is None:
        return True
    if isinstance(v, str):
        return v.strip() == ""
    try:
        return bool(pd.isna(v))
    except (TypeError, ValueError):
        return False


def _testo(v) -> str:
    if _vuoto(v):
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, (datetime, pd.Timestamp)):
        return v.strftime("%Y-%m-%d")
    return str(v).strip()


def _p_bool(v) -> bool:
    if _vuoto(v):
        return False
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return v != 0
    return _norm(v) in VERI or str(v).strip() in {"✓", "✔", "★", "*"}


def _p_annata(v) -> str:
    if _vuoto(v):
        return ""
    if isinstance(v, (datetime, pd.Timestamp, date)):
        return str(v.year)
    if isinstance(v, (int, float)) and float(v).is_integer():
        return str(int(v))
    return str(v).strip()


def _p_data(v) -> str:
    """Data -> 'YYYY-MM-DD'; testo non interpretabile (es. 'regalo') resta testo."""
    if _vuoto(v):
        return ""
    if isinstance(v, (datetime, pd.Timestamp)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, date):
        return v.isoformat()
    s = str(v).strip()
    for fmt in ("%d/%m/%Y", "%d/%m/%y", "%Y-%m-%d", "%d-%m-%Y", "%d.%m.%Y",
                "%Y-%m-%d %H:%M:%S", "%m/%Y"):
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError:
            pass
    return s


def _p_numero(v) -> float | None:
    if _vuoto(v) or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace("€", "").replace(" ", "").strip()
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def _p_int(v, default: int = 1) -> int:
    n = _p_numero(v)
    return default if n is None else int(round(n))


def _p_litri(v, formato: str) -> float:
    x = _p_numero(v)
    if x is not None and x > 0:
        if x >= 100:      # millilitri (750)
            x /= 1000
        elif x >= 20:     # centilitri (75)
            x /= 100
        return round(x, 4)
    return FORMATI_LITRI.get(_norm(formato), 0.75)


def _is_standard(litri) -> bool:
    return litri is None or abs(float(litri) - 0.75) < 0.005


def _compatibile(litri, tipo_ripiano: str) -> bool:
    grande = (litri or 0.75) > 1.0
    return grande == (tipo_ripiano == "Magnum")


def _fmt_litri(litri) -> str:
    return f"{float(litri):.3f}".rstrip("0").rstrip(".").replace(".", ",") + " L"


def formato_label(formato: str, litri) -> str:
    if formato:
        if _is_standard(litri) or any(c.isdigit() for c in formato):
            return formato
        return f"{formato} ({_fmt_litri(litri)})"
    return "Standard" if _is_standard(litri) else _fmt_litri(litri)


def _data_it(s) -> str:
    if not s:
        return ""
    try:
        return datetime.strptime(str(s)[:10], "%Y-%m-%d").strftime("%d/%m/%Y")
    except ValueError:
        return str(s)


def _euro(x) -> str:
    return f"€ {x:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


# ==========================================================================
# Import / Export Excel
# ==========================================================================
def _canon(x) -> str:
    if _vuoto(x):
        return ""
    n = _norm(x)
    for chiave, alias in ALIAS.items():
        if n in alias:
            return chiave
    return n


def _tabella(raw: pd.DataFrame) -> pd.DataFrame:
    """Trova la riga d'intestazione (entro le prime 15) e rinomina le colonne."""
    for i in range(min(15, len(raw))):
        if {"cantina", "vino"} <= {_canon(x) for x in raw.iloc[i].tolist()}:
            intestazioni = [_canon(x) or f"_col{j}" for j, x in enumerate(raw.iloc[i].tolist())]
            df = raw.iloc[i + 1:].copy()
            df.columns = intestazioni
            return df.loc[:, ~pd.Index(df.columns).duplicated()]
    raise ValueError("intestazione con le colonne 'Cantina' e 'Vino' non trovata")


def _trova_foglio(fogli: dict, nome: str):
    for k, v in fogli.items():
        if _norm(k) == _norm(nome):
            return v
    return None


def analizza_excel(file) -> dict:
    fogli = pd.read_excel(file, sheet_name=None, header=None, dtype=object, engine="openpyxl")
    out = {"disponibili": [], "consumati": [], "struttura": [], "avvisi": []}

    for nome_foglio, chiave in (("Disponibili", "disponibili"), ("Consumati", "consumati")):
        raw = _trova_foglio(fogli, nome_foglio)
        if raw is None:
            out["avvisi"].append(f"Foglio '{nome_foglio}' non trovato: ignorato.")
            continue
        try:
            df = _tabella(raw)
        except ValueError as e:
            out["avvisi"].append(f"Foglio '{nome_foglio}': {e}.")
            continue
        for r in df.to_dict("records"):
            cantina, vino = _testo(r.get("cantina")), _testo(r.get("vino"))
            if not cantina and not vino:
                continue
            n = _p_int(r.get("n_bottiglie"), 1)
            if n <= 0:
                out["avvisi"].append(f"{nome_foglio}: '{cantina} {vino}' con N° bottiglie = {n}: saltata.")
                continue
            disp = chiave == "disponibili"
            formato = _testo(r.get("formato")) if disp else ""
            tipologia = _tipologia_valida(_testo(r.get("tipologia"))) or indovina_tipologia(cantina, vino)
            posizioni = _p_posizioni(r.get("posizione")) if disp else []
            if len(posizioni) > n:
                out["avvisi"].append(f"'{cantina} {vino}': {len(posizioni)} posizioni per {n} bottiglie, "
                                     "quelle in più vengono ignorate.")
            out[chiave].append({
                "alto_pregio": _p_bool(r.get("alto_pregio")) if disp else False,
                "cantina": cantina, "vino": vino,
                "annata": _p_annata(r.get("annata")),
                "data_acquisto": _p_data(r.get("data_acquisto")),
                "prezzo": _p_numero(r.get("prezzo")),
                "n": n, "formato": formato,
                "litri": _p_litri(r.get("litri"), formato) if disp else 0.75,
                "note": _testo(r.get("note")),
                "tipologia": tipologia,
                "posizioni": posizioni[:n],
                "data_consumo": _p_data(r.get("data_consumo")) if not disp else None,
                "occasione": _testo(r.get("occasione")) if not disp else None,
            })

    raw = _trova_foglio(fogli, FOGLIO_STRUTTURA)
    if raw is not None:
        out["struttura"] = _leggi_struttura(raw, out["avvisi"])
    return out


def _leggi_struttura(raw: pd.DataFrame, avvisi: list) -> list[dict]:
    for i in range(min(15, len(raw))):
        intest = [_norm(x) if not _vuoto(x) else "" for x in raw.iloc[i].tolist()]
        if "cantinetta" in intest and "ripiano" in intest:
            break
    else:
        avvisi.append(f"Foglio '{FOGLIO_STRUTTURA}': intestazione non trovata, ignorato.")
        return []
    idx = {nome: intest.index(nome) for nome in intest if nome}
    out = []
    for riga in raw.iloc[i + 1:].itertuples(index=False):
        riga = list(riga)

        def val(*nomi):
            for n in nomi:
                if n in idx:
                    return riga[idx[n]]
            return None
        cont, rip = _testo(val("cantinetta")), _testo(val("ripiano"))
        if not cont or not rip:
            continue
        tipo = _testo(val("tiporipiano", "tipo"))
        disp = _testo(val("disposizione"))
        out.append({
            "cantinetta": cont, "ripiano": rip,
            "ordine": _p_int(val("ordine", "posizione"), len(out) + 1),
            "posti": max(1, _p_int(val("posti", "slot", "numeroposti"), 8)),
            "tipo": "Magnum" if _norm(tipo) == "magnum" else "Standard",
            "disposizione": "Allineata" if _norm(disp).startswith("allin") else "Testa-coda",
        })
    return out


def _p_posizioni(v) -> list[str]:
    if _vuoto(v):
        return []
    return [p.strip() for p in re.split(r"[;\n]", str(v)) if p.strip()]


def _scomponi_posizione(testo: str):
    """'Cantina Marco › Ripiano 7 › 2' -> ('Cantina Marco', 'Ripiano 7', 2)."""
    parti = [p.strip() for p in re.split(r"[›>|/\\]", testo) if p.strip()]
    if len(parti) < 2:
        return None
    m = re.search(r"\d+", parti[-1])
    if not m:
        return None
    return (parti[-3] if len(parti) >= 3 else None), parti[-2], int(m.group())


def _inserisci(conn, rec: dict, stato: str = "disponibile") -> list[int]:
    lotto = uuid.uuid4().hex[:10]
    ids = []
    for i in range(1, rec["n"] + 1):
        cur = conn.execute(
            """INSERT INTO vini_bottiglie (lotto, indice_lotto, totale_lotto, alto_pregio, cantina,
                   vino, annata, data_acquisto, prezzo, formato, litri, note, tipologia, stato,
                   data_consumo, occasione)
               VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            (lotto, i, rec["n"], int(bool(rec.get("alto_pregio"))), rec["cantina"], rec["vino"],
             rec["annata"], rec["data_acquisto"], rec["prezzo"], rec.get("formato") or "",
             rec.get("litri") or 0.75, rec.get("note") or "",
             rec.get("tipologia") or indovina_tipologia(rec["cantina"], rec["vino"]), stato,
             rec.get("data_consumo"), rec.get("occasione")),
        )
        ids.append(cur.lastrowid)
    return ids


def _chiave_vino(cantina, vino, annata, litri) -> tuple:
    return (_norm(cantina), _norm(vino), _norm(annata), round(float(litri or 0.75), 3))


def _applica_struttura(conn, struttura: list[dict], avvisi: list) -> int:
    fatti = 0
    for s in struttura:
        riga = conn.execute("SELECT id FROM vini_contenitori WHERE nome=?", (s["cantinetta"],)).fetchone()
        if riga:
            cid = riga[0]
        else:
            ordine = conn.execute("SELECT COALESCE(MAX(ordine),0)+1 FROM vini_contenitori").fetchone()[0]
            cid = conn.execute("INSERT INTO vini_contenitori (nome, ordine) VALUES (?,?)",
                               (s["cantinetta"], ordine)).lastrowid
        rip = next((r for r in conn.execute("SELECT id, nome FROM vini_ripiani WHERE contenitore_id=?", (cid,))
                    if _norm(r["nome"]) == _norm(s["ripiano"])), None)
        if rip:
            occupato = conn.execute("SELECT COALESCE(MAX(slot_num),0) FROM vini_bottiglie WHERE ripiano_id=?",
                                    (rip["id"],)).fetchone()[0]
            if s["posti"] < occupato:
                avvisi.append(f"{s['cantinetta']} › {s['ripiano']}: non riduco a {s['posti']} posti "
                              f"perché il posto {occupato} è occupato.")
                s = {**s, "posti": occupato}
            conn.execute("""UPDATE vini_ripiani SET posizione=?, num_slot=?, tipo_formato=?, disposizione=?
                            WHERE id=?""", (s["ordine"], s["posti"], s["tipo"], s["disposizione"], rip["id"]))
        else:
            conn.execute("""INSERT INTO vini_ripiani (contenitore_id, posizione, nome, num_slot, tipo_formato,
                            disposizione) VALUES (?,?,?,?,?,?)""",
                         (cid, s["ordine"], s["ripiano"], s["posti"], s["tipo"], s["disposizione"]))
        fatti += 1
    return fatti


def _risolvi_posizione(conn, testo: str):
    """Ritorna (ripiano_id, posto) oppure un messaggio d'errore (str)."""
    parti = _scomponi_posizione(testo)
    if not parti:
        return f"posizione '{testo}' non leggibile (formato: Cantinetta › Ripiano › posto)"
    cont, rip, posto = parti
    righe = conn.execute("""SELECT r.id, r.nome, r.posizione, r.num_slot, c.nome AS cont
                            FROM vini_ripiani r JOIN vini_contenitori c ON c.id=r.contenitore_id""").fetchall()
    if cont:
        righe = [r for r in righe if _norm(r["cont"]) == _norm(cont)]
        if not righe:
            return f"cantinetta '{cont}' inesistente"
    n_rip = re.fullmatch(r"(?:ripiano|r)?(\d+)", _norm(rip))
    cand = [r for r in righe if _norm(r["nome"]) == _norm(rip)] or \
           ([r for r in righe if n_rip and r["posizione"] == int(n_rip.group(1))])
    if not cand:
        return f"ripiano '{rip}' inesistente"
    r = cand[0]
    if not 1 <= posto <= r["num_slot"]:
        return f"il {r['nome'] or 'ripiano'} ha solo {r['num_slot']} posti (richiesto {posto})"
    occ = conn.execute("SELECT 1 FROM vini_bottiglie WHERE ripiano_id=? AND slot_num=?", (r["id"], posto)).fetchone()
    if occ:
        return f"posto '{testo}' già occupato"
    return r["id"], posto


def importa(dati: dict, sostituisci: bool, mantieni_posizioni: bool) -> dict:
    esito = {"disponibili": 0, "consumati": 0, "posizioni": 0, "ripiani": 0, "avvisi": []}
    with db.connessione() as conn:
        memoria: dict[tuple, list] = {}
        if sostituisci:
            if mantieni_posizioni:
                for r in conn.execute(
                        """SELECT cantina, vino, annata, litri, ripiano_id, slot_num FROM vini_bottiglie
                           WHERE stato='disponibile' AND ripiano_id IS NOT NULL
                           ORDER BY ripiano_id, slot_num"""):
                    memoria.setdefault(_chiave_vino(r["cantina"], r["vino"], r["annata"], r["litri"]),
                                       []).append((r["ripiano_id"], r["slot_num"]))
            conn.execute("DELETE FROM vini_bottiglie")
        if dati.get("struttura"):
            esito["ripiani"] = _applica_struttura(conn, dati["struttura"], esito["avvisi"])

        def libero(rip_id, posto):
            return conn.execute("SELECT 1 FROM vini_bottiglie WHERE ripiano_id=? AND slot_num=?",
                                (rip_id, posto)).fetchone() is None

        for rec in dati["disponibili"]:
            ids = _inserisci(conn, rec, "disponibile")
            esito["disponibili"] += len(ids)
            coda = memoria.get(_chiave_vino(rec["cantina"], rec["vino"], rec["annata"], rec["litri"]), [])
            for i, bid in enumerate(ids):
                dove = None
                if i < len(rec.get("posizioni", [])) and _norm(rec["posizioni"][i]).startswith("fuori"):
                    conn.execute("UPDATE vini_bottiglie SET fuori_cantina=1 WHERE id=?", (bid,))
                elif i < len(rec.get("posizioni", [])):
                    ris = _risolvi_posizione(conn, rec["posizioni"][i])
                    if isinstance(ris, str):
                        esito["avvisi"].append(f"{rec['cantina']} – {rec['vino']}: {ris} → in Zona di stoccaggio.")
                    else:
                        dove = ris
                elif coda:
                    cand = coda.pop(0)
                    dove = cand if libero(*cand) else None
                if dove:
                    conn.execute("UPDATE vini_bottiglie SET ripiano_id=?, slot_num=? WHERE id=?", (*dove, bid))
                    esito["posizioni"] += 1
        for rec in dati["consumati"]:
            esito["consumati"] += len(_inserisci(conn, rec, "consumata"))
    return esito


def _cella_data(s):
    if not s:
        return None
    try:
        return datetime.strptime(str(s)[:10], "%Y-%m-%d")
    except ValueError:
        return s  # testo, es. 'regalo'


def _cella_annata(s):
    return int(s) if s and str(s).isdigit() else (s or None)


def testo_posizione(contenitore, ripiano_nome, ripiano_pos, slot) -> str:
    return f"{contenitore} › {_nome_ripiano(ripiano_nome, ripiano_pos)} › {int(slot)}"


def esporta_excel() -> bytes:
    disp = db.leggi_df("""
        SELECT b.alto_pregio, COALESCE(b.cantina,'') AS cantina, COALESCE(b.vino,'') AS vino,
               COALESCE(b.annata,'') AS annata, COALESCE(b.data_acquisto,'') AS data_acquisto,
               b.prezzo, COALESCE(b.formato,'') AS formato, b.litri, COALESCE(b.note,'') AS note,
               COALESCE(b.tipologia,'') AS tipologia,
               c.nome AS cont, r.nome AS rnome, r.posizione AS rpos, b.slot_num,
               COALESCE(b.fuori_cantina,0) AS fuori
        FROM vini_bottiglie b
        LEFT JOIN vini_ripiani r ON r.id = b.ripiano_id
        LEFT JOIN vini_contenitori c ON c.id = r.contenitore_id
        WHERE b.stato='disponibile'
        ORDER BY c.ordine, c.nome, r.posizione, b.slot_num""")
    cons = db.leggi_df("""SELECT COALESCE(cantina,'') AS cantina, COALESCE(vino,'') AS vino,
                                 COALESCE(annata,'') AS annata, COALESCE(data_acquisto,'') AS data_acquisto,
                                 prezzo, COALESCE(data_consumo,'') AS data_consumo,
                                 COALESCE(occasione,'') AS occasione, COALESCE(tipologia,'') AS tipologia
                          FROM vini_bottiglie WHERE stato='consumata'""")
    strut = db.leggi("""SELECT c.nome AS cont, r.nome, r.posizione, r.num_slot, r.tipo_formato, r.disposizione
                        FROM vini_ripiani r JOIN vini_contenitori c ON c.id=r.contenitore_id
                        ORDER BY c.ordine, c.nome, r.posizione""")

    def _num(x):
        return None if _vuoto(x) else float(x)

    righe_disp = []
    if not disp.empty:
        disp = disp.sort_values("fuori", kind="stable")  # prima le posizioni, poi "Fuori cantina"
        disp["pos"] = [testo_posizione(c, rn, rp, s) if not _vuoto(s) else (FUORI if f else "")
                       for c, rn, rp, s, f in zip(disp["cont"], disp["rnome"], disp["rpos"], disp["slot_num"],
                                                  disp["fuori"])]
        chiavi = ["alto_pregio", "cantina", "vino", "annata", "data_acquisto", "prezzo",
                  "formato", "litri", "note", "tipologia"]
        g = (disp.groupby(chiavi, dropna=False, sort=False)
             .agg(n=("pos", "size"), pos=("pos", lambda s: "; ".join(p for p in s if p)))
             .reset_index().sort_values(["cantina", "vino", "annata"], key=lambda c: c.str.lower()))
        righe_disp = [[bool(r.alto_pregio), r.cantina, r.vino, _cella_annata(r.annata),
                       _cella_data(r.data_acquisto), _num(r.prezzo), int(r.n), r.formato or None,
                       _num(r.litri), r.note or None, r.tipologia or None, r.pos or None]
                      for r in g.itertuples()]
    righe_cons = []
    if not cons.empty:
        g = (cons.groupby(list(cons.columns), dropna=False, sort=False).size().reset_index(name="n")
             .sort_values("data_consumo", ascending=False))
        righe_cons = [[r.cantina, r.vino, _cella_annata(r.annata), _cella_data(r.data_acquisto),
                       _num(r.prezzo), int(r.n), _cella_data(r.data_consumo), r.occasione or None,
                       r.tipologia or None] for r in g.itertuples()]
    righe_strut = [[s["cont"], _nome_ripiano(s["nome"], s["posizione"]), s["posizione"], s["num_slot"],
                    s["tipo_formato"], s["disposizione"]] for s in strut]

    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as xw:
        fogli = (("Disponibili", COLONNE_DISPONIBILI, righe_disp),
                 ("Consumati", COLONNE_CONSUMATI, righe_cons),
                 (FOGLIO_STRUTTURA, COLONNE_STRUTTURA, righe_strut))
        for nome, colonne, righe in fogli:
            pd.DataFrame(righe, columns=colonne).to_excel(xw, sheet_name=nome, index=False)
        from openpyxl.styles import Font, PatternFill
        larghezze = {"Alto pregio": 11, "Cantina": 28, "Vino": 40, "Annata": 9, "Data acquisto": 14,
                     "Prezzo": 11, "N° bottiglie": 12, "Formato": 11, "Lt": 8, "Note": 30,
                     "Data consumo": 14, "Occasione": 30, "Tipologia": 13, "Posizione": 60,
                     "Cantinetta": 24, "Ripiano": 16, "Tipo ripiano": 13, "Disposizione": 14}
        for nome, colonne, _ in fogli:
            ws = xw.sheets[nome]
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for j, col in enumerate(colonne, start=1):
                lettera = ws.cell(row=1, column=j).column_letter
                ws.column_dimensions[lettera].width = larghezze.get(col, 12)
                h = ws.cell(row=1, column=j)
                h.font = Font(bold=True, color="FFFFFF")
                h.fill = PatternFill("solid", fgColor="7B1E3A" if col not in ("Tipologia", "Posizione")
                                     else "9C6B3C")
                for cella in ws[lettera][1:]:
                    if isinstance(cella.value, datetime):
                        cella.number_format = "DD/MM/YYYY"
                    elif col == "Prezzo":
                        cella.number_format = '#,##0.00 "€"'
                    elif col == "Lt":
                        cella.number_format = "0.000"
    return buf.getvalue()


# ==========================================================================
# Accesso ai dati
# ==========================================================================
FUORI = "Fuori cantina"
SQL_STOCCAGGIO = """SELECT * FROM vini_bottiglie WHERE stato='disponibile' AND ripiano_id IS NULL
                     AND COALESCE(fuori_cantina,0)=0 ORDER BY alto_pregio DESC, cantina, vino, annata, indice_lotto"""
SQL_FUORI = """SELECT * FROM vini_bottiglie WHERE stato='disponibile' AND ripiano_id IS NULL
                AND fuori_cantina=1 ORDER BY alto_pregio DESC, cantina, vino, annata, indice_lotto"""
SQL_BOTTIGLIE = """
SELECT b.*, r.nome AS ripiano_nome, r.posizione AS ripiano_pos, r.tipo_formato, r.disposizione,
       c.id AS contenitore_id, c.nome AS contenitore_nome
FROM vini_bottiglie b
LEFT JOIN vini_ripiani r ON r.id = b.ripiano_id
LEFT JOIN vini_contenitori c ON c.id = r.contenitore_id
"""


def _bottiglia(bid: int) -> dict | None:
    righe = db.leggi(SQL_BOTTIGLIE + " WHERE b.id = ?", (bid,))
    return righe[0] if righe else None


def _nome_ripiano(nome, posizione) -> str:
    return nome or f"Ripiano {posizione}"


def _posizione(b: dict) -> str:
    if _vuoto(b.get("ripiano_id")):
        return FUORI if not _vuoto(b.get("fuori_cantina")) and int(b["fuori_cantina"]) else "Zona di stoccaggio"
    slot = int(b["slot_num"])
    pos = None if _vuoto(b.get("ripiano_pos")) else int(b["ripiano_pos"])
    orient = orientamento(b.get("disposizione") or "", slot)
    return (f"{b['contenitore_nome']} › {_nome_ripiano(b['ripiano_nome'], pos)} › "
            f"posto {slot}" + (f" ({orient})" if orient else ""))


def etichetta(b: dict, con_id: bool = True) -> str:
    s = f"{b['cantina']} – {b['vino']}"
    if b.get("annata"):
        s += f" {b['annata']}"
    if b.get("alto_pregio"):
        s += " ★"
    if not _is_standard(b.get("litri")) or b.get("formato"):
        s += f" · {formato_label(b.get('formato') or '', b.get('litri'))}"
    if (b.get("totale_lotto") or 1) > 1:
        s += f" · bott. {b['indice_lotto']}/{b['totale_lotto']}"
    if con_id:
        s += f"  [#{b['id']}]"
    return s


def _ripiani(contenitore_id: int | None = None) -> list[dict]:
    sql = """SELECT r.*, c.nome AS contenitore_nome FROM vini_ripiani r
             JOIN vini_contenitori c ON c.id = r.contenitore_id"""
    params: tuple = ()
    if contenitore_id is not None:
        sql += " WHERE r.contenitore_id = ?"
        params = (contenitore_id,)
    return db.leggi(sql + " ORDER BY c.ordine, c.nome, r.posizione", params)


def _occupati() -> set[tuple[int, int]]:
    return {(r["ripiano_id"], r["slot_num"]) for r in db.leggi(
        "SELECT ripiano_id, slot_num FROM vini_bottiglie WHERE stato='disponibile' AND ripiano_id IS NOT NULL")}


def slot_liberi(contenitore_id: int | None = None) -> list[dict]:
    occ = _occupati()
    out = []
    for r in _ripiani(contenitore_id):
        for n in range(1, r["num_slot"] + 1):
            if (r["id"], n) not in occ:
                orient = orientamento(r["disposizione"], n)
                out.append({"ripiano_id": r["id"], "slot_num": n, "tipo": r["tipo_formato"],
                            "label": f"{r['contenitore_nome']} › "
                                     f"{_nome_ripiano(r['nome'], r['posizione'])} › posto {n}"
                                     + (f" ({orient})" if orient else "")
                                     + (" · Magnum" if r["tipo_formato"] == "Magnum" else "")})
    return out


def assegna(bid: int, ripiano_id: int, slot_num: int) -> tuple[bool, str]:
    rip = db.leggi("SELECT * FROM vini_ripiani WHERE id=?", (ripiano_id,))
    if not rip or not (1 <= slot_num <= rip[0]["num_slot"]):
        return False, "Posto inesistente."
    occupante = db.leggi_valore(
        "SELECT id FROM vini_bottiglie WHERE ripiano_id=? AND slot_num=? AND id<>?",
        (ripiano_id, slot_num, bid))
    if occupante:
        return False, "Il posto è già occupato."
    try:
        db.esegui("UPDATE vini_bottiglie SET ripiano_id=?, slot_num=?, fuori_cantina=0 "
                  "WHERE id=? AND stato='disponibile'",
                  (ripiano_id, slot_num, bid))
    except sqlite3.IntegrityError:
        return False, "Il posto è già occupato."
    return True, "Bottiglia posizionata."


def sposta_o_scambia(bid: int, ripiano_id: int, posto: int) -> tuple[bool, str]:
    """Sposta la bottiglia nel posto; se è occupato scambia le due bottiglie."""
    b = _bottiglia(bid)
    rip = db.leggi("SELECT * FROM vini_ripiani WHERE id=?", (ripiano_id,))
    if not b or b["stato"] != "disponibile" or not rip or not 1 <= posto <= rip[0]["num_slot"]:
        return False, "Spostamento non valido."
    rip = rip[0]
    if not _compatibile(b["litri"], rip["tipo_formato"]):
        return False, (f"{b['vino']} ({formato_label(b['formato'] or '', b['litri'])}) non entra in un "
                       f"ripiano {rip['tipo_formato']}.")
    altra = db.leggi("SELECT * FROM vini_bottiglie WHERE ripiano_id=? AND slot_num=? AND id<>?",
                     (ripiano_id, posto, bid))
    if altra and b["ripiano_id"] and not _compatibile(altra[0]["litri"], b["tipo_formato"]):
        return False, f"Scambio impossibile: {altra[0]['vino']} non entra nel posto di partenza."
    with db.connessione() as conn:
        conn.execute("UPDATE vini_bottiglie SET ripiano_id=NULL, slot_num=NULL WHERE id=?", (bid,))
        if altra:
            conn.execute("UPDATE vini_bottiglie SET ripiano_id=?, slot_num=?, fuori_cantina=? WHERE id=?",
                         (b["ripiano_id"], b["slot_num"], 0 if b["ripiano_id"] else int(b.get("fuori_cantina") or 0),
                          altra[0]["id"]))
        conn.execute("UPDATE vini_bottiglie SET ripiano_id=?, slot_num=?, fuori_cantina=0 WHERE id=?",
                     (ripiano_id, posto, bid))
    if altra:
        dove = ("prende il posto lasciato libero" if b["ripiano_id"] else
                "va Fuori cantina" if b.get("fuori_cantina") else "va in Zona di stoccaggio")
        return True, f"Scambio: {b['vino']} ↔ {altra[0]['vino']} ({altra[0]['vino']} {dove})."
    return True, f"{b['vino']} spostata nel posto {posto}."


def togli_dallo_slot(bid: int) -> None:
    """Porta la bottiglia in Zona di stoccaggio (resta in cantina)."""
    db.esegui("UPDATE vini_bottiglie SET ripiano_id=NULL, slot_num=NULL, fuori_cantina=0 WHERE id=?", (bid,))


def metti_fuori(bid: int) -> None:
    """Toglie la bottiglia dalla cantina: resta tra le disponibili, nell'elenco Fuori cantina / da posizionare."""
    db.esegui("UPDATE vini_bottiglie SET ripiano_id=NULL, slot_num=NULL, fuori_cantina=1 WHERE id=?", (bid,))


def consuma(bid: int, data_consumo: date, occasione: str) -> None:
    db.esegui("""UPDATE vini_bottiglie SET stato='consumata', data_consumo=?, occasione=?,
                        ripiano_id=NULL, slot_num=NULL, fuori_cantina=0 WHERE id=?""",
              (data_consumo.isoformat(), occasione.strip(), bid))


def ripristina(bid: int) -> None:
    db.esegui("""UPDATE vini_bottiglie SET stato='disponibile', data_consumo=NULL, occasione=NULL
                 WHERE id=?""", (bid,))


def auto_posiziona(ids: list[int], contenitore_id: int | None) -> tuple[int, int]:
    liberi = slot_liberi(contenitore_id)
    bottiglie = {b["id"]: b for b in db.leggi(
        f"SELECT * FROM vini_bottiglie WHERE id IN ({','.join('?' * len(ids))})", tuple(ids))} if ids else {}
    fatte = 0
    for bid in ids:
        b = bottiglie.get(bid)
        if not b:
            continue
        for i, s in enumerate(liberi):
            if _compatibile(b["litri"], s["tipo"]):
                ok, _ = assegna(bid, s["ripiano_id"], s["slot_num"])
                if ok:
                    fatte += 1
                    liberi.pop(i)
                break
    return fatte, len(ids) - fatte


# ==========================================================================
# UI - utilità
# ==========================================================================
def _flash(msg: str, icona: str = "✅") -> None:
    st.session_state.setdefault("_vini_flash", []).append((msg, icona))


def _mostra_flash() -> None:
    for msg, icona in st.session_state.pop("_vini_flash", []):
        st.toast(msg, icon=icona)


CSS = """
<style>
.vslot{border-radius:10px;padding:6px 8px 6px 10px;height:126px;overflow:hidden;font-size:.76rem;
       line-height:1.25;margin-bottom:4px;color:#2b2b2b;position:relative;box-sizing:border-box;
       background:#f7f4f1;border:1px solid #ddd3cb}
.vslot.libero{border:2px dashed #43a047;background:#eef8ee;display:flex;flex-direction:column;
       align-items:center;justify-content:center;text-align:center}
.vslot.pregio{box-shadow:0 0 0 2px #c9a227 inset}
.vstripe{position:absolute;left:0;top:0;bottom:0;width:7px}
.vnum{position:absolute;top:3px;right:7px;font-size:.66rem;color:#8a8a8a}
.vlib{color:#2e7d32;font-weight:700;letter-spacing:1px;font-size:.8rem}
.vlibsub{color:#5d8f60;font-size:.68rem}
.vcant{font-weight:700;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden;
       padding-right:22px}
.vvino{display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden}
.vann{font-weight:700;color:#7b1e3a}
.vbadge{display:inline-block;padding:0 6px;border-radius:6px;font-size:.64rem;margin:2px 3px 0 0;color:#fff}
.vbadge.fmt{background:#3949ab}.vbadge.star{background:#c9a227}
.vrip{font-weight:600;margin:12px 0 4px 0;padding:5px 10px;border-radius:6px;background:rgba(156,107,60,.16)}
.vrip.magnum{background:rgba(57,73,171,.12)}
.vrip .vconta{float:right;font-weight:500;font-size:.85rem}
.vdot{display:inline-block;width:11px;height:11px;border-radius:50%;vertical-align:middle;margin:0 3px 0 10px}
.vlegenda span{display:inline-block;margin-right:12px;font-size:.8rem}
.vq{display:inline-block;width:12px;height:12px;border-radius:3px;vertical-align:middle;margin-right:4px}
</style>
"""


def _colore(tipologia: str) -> str:
    return COLORI_TIPOLOGIA.get(tipologia or "", COLORI_TIPOLOGIA["Altro"])


def _html_slot(n: int | None, b: dict | None, rip: dict | None = None) -> str:
    """Card di un posto. n=None per le bottiglie in Zona di stoccaggio."""
    orient = orientamento(rip["disposizione"], n) if rip and n else ""
    simbolo = {"fondo": "◉ fondo", "collo": "• collo"}.get(orient, "")
    etich_num = f"{n} {simbolo[0]}" if n and simbolo else (str(n) if n else "")
    if b is None:
        sub = " · ".join(x for x in (simbolo, "Magnum" if rip and rip["tipo_formato"] == "Magnum" else "") if x)
        return (f'<div class="vslot libero"><div class="vnum">{n}</div><div class="vlib">LIBERO</div>'
                f'<div class="vlibsub">{sub}</div></div>')
    e = html.escape
    classe = "vslot" + (" pregio" if b["alto_pregio"] else "")
    badges = ""
    if b["alto_pregio"]:
        badges += '<span class="vbadge star">★</span>'
    if not _is_standard(b["litri"]) or b["formato"]:
        badges += f'<span class="vbadge fmt">{e(formato_label(b["formato"] or "", b["litri"]))}</span>'
    titolo = e(etichetta(b, con_id=False) + (f" · {b.get('tipologia')}" if b.get("tipologia") else ""))
    return (f'<div class="{classe}" title="{titolo}">'
            f'<div class="vstripe" style="background:{_colore(b.get("tipologia"))}"></div>'
            f'<div class="vnum">{etich_num}</div>'
            f'<div class="vcant">{e(b["cantina"])}</div>'
            f'<div class="vvino">{e(b["vino"])}</div>'
            f'<div><span class="vann">{e(b["annata"] or "")}</span> {badges}</div></div>')


def _html_conteggi(bottiglie: list[dict]) -> str:
    conta: dict[str, int] = {}
    for b in bottiglie:
        conta[b.get("tipologia") or "Altro"] = conta.get(b.get("tipologia") or "Altro", 0) + 1
    return "".join(f'<span class="vdot" style="background:{_colore(t)}"></span>{n}'
                   for t, n in sorted(conta.items(), key=lambda x: TIPOLOGIE.index(x[0])
                                      if x[0] in TIPOLOGIE else 99))


# ==========================================================================
# Dialoghi
# ==========================================================================
def _html_immagine(p, altezza: int) -> str:
    """Immagine locale incorporata, ridimensionata senza deformarla entro l'altezza indicata."""
    import base64
    dati = base64.b64encode(Path(p).read_bytes()).decode()
    return (f'<div style="height:{altezza}px;display:flex;align-items:center;justify-content:center;'
            f'background:#faf8f5;border-radius:10px;overflow:hidden">'
            f'<img src="data:image/jpeg;base64,{dati}" style="max-height:100%;max-width:100%;object-fit:contain"></div>')


def _blocco_etichetta(b: dict) -> None:
    """Immagine dell'etichetta: alla prima apertura la cerca sul web in automatico."""
    info = et.leggi(b["cantina"], b["vino"], b["annata"])
    if et.da_riprovare(info):
        with st.spinner("Cerco l'etichetta sul web…"):
            et.recupera_automatica(b["cantina"], b["vino"], b["annata"], limite_s=40)
        info = et.leggi(b["cantina"], b["vino"], b["annata"])
    p = et.percorso(info)
    if p:
        st.markdown(_html_immagine(p, 330), unsafe_allow_html=True)
        if info.get("pagina"):
            dominio = re.sub(r"^www\.", "", urllib.parse.urlparse(info["pagina"]).netloc)
            st.caption(f"🏷️ [{dominio}]({info['pagina']})")
        elif info.get("fonte") == "Caricata":
            st.caption("🏷️ Foto caricata da te")
    else:
        st.markdown('<div style="border:1px dashed #ccb;border-radius:10px;height:190px;display:flex;'
                    'align-items:center;justify-content:center;color:#998;text-align:center;font-size:.85rem">'
                    '🏷️<br>Etichetta<br>non trovata</div>', unsafe_allow_html=True)
        if (info or {}).get("esito") == "errore rete":
            st.caption("Le fonti web ora non rispondono: l'app riproverà da sola più tardi.")
        else:
            st.caption("L'app riproverà da sola nei prossimi giorni.")


def _gestisci_etichetta(b: dict) -> None:
    k = et.chiave(b["cantina"], b["vino"], b["annata"])
    st.caption("L'etichetta vale per tutte le bottiglie di questo vino e annata. Scegli l'immagine giusta "
               "tra i risultati del web, oppure carica una tua foto.")
    c1, c2 = st.columns([4, 1])
    testo = c1.text_input("Testo di ricerca", et.query(b["cantina"], b["vino"], b["annata"]), key=f"et_q_{k}")
    c2.write("")
    c2.write("")
    if c2.button("🔎 Cerca", key=f"et_cerca_{k}", width="stretch"):
        try:
            with st.spinner("Cerco immagini…"):
                st.session_state[f"et_cand_{k}"] = et.cerca_candidati(b["cantina"], b["vino"], b["annata"],
                                                                      n=8, testo=testo)
        except Exception as e:
            st.error(f"Ricerca non riuscita (connessione assente?): {e}")
    cand = st.session_state.get(f"et_cand_{k}")
    if cand == []:
        st.info("Nessuna immagine trovata: prova a cambiare il testo di ricerca.")
    if cand:
        for inizio in range(0, len(cand), 4):
            cols = st.columns(4)
            for j, c in enumerate(cand[inizio:inizio + 4]):
                with cols[j]:
                    st.image(c["miniatura"], width="stretch")
                    st.caption((c.get("titolo") or "")[:60])
                    if st.button("✔ Usa questa", key=f"et_usa_{k}_{inizio + j}", width="stretch"):
                        try:
                            et.usa_candidato(b["cantina"], b["vino"], b["annata"], c)
                            st.session_state.pop(f"et_cand_{k}", None)
                            _flash("Etichetta aggiornata.", "🏷️")
                            st.rerun()
                        except Exception as e:
                            st.error(str(e))
    with st.expander("📷 Carica una tua foto o incolla l'indirizzo di un'immagine"):
        foto = st.file_uploader("Foto dell'etichetta", type=["jpg", "jpeg", "png", "webp"], key=f"et_up_{k}")
        if foto is not None and st.button("💾 Salva la foto", key=f"et_upok_{k}"):
            try:
                et.salva_caricata(b["cantina"], b["vino"], b["annata"], foto.getvalue())
                _flash("Foto dell'etichetta salvata.", "🏷️")
                st.rerun()
            except Exception as e:
                st.error(f"Immagine non valida: {e}")
        url = st.text_input("Indirizzo (URL) di un'immagine", key=f"et_url_{k}")
        if url and st.button("⬇️ Usa questo indirizzo", key=f"et_urlok_{k}"):
            try:
                et.da_url(b["cantina"], b["vino"], b["annata"], url)
                _flash("Etichetta aggiornata.", "🏷️")
                st.rerun()
            except Exception as e:
                st.error(str(e))
    if et.percorso(et.leggi(b["cantina"], b["vino"], b["annata"])) and st.button("🗑️ Rimuovi l'etichetta",
                                                                                key=f"et_del_{k}"):
        et.rimuovi(b["cantina"], b["vino"], b["annata"])
        _flash("Etichetta rimossa.", "🗑️")
        st.rerun()


@st.dialog("🍷 Scheda bottiglia", width="large")
def dialog_bottiglia(bid: int):
    b = _bottiglia(bid)
    if not b:
        st.error("Bottiglia non trovata.")
        return
    st.markdown(f"### {html.escape(b['cantina'])} – {html.escape(b['vino'])} {b['annata'] or ''}"
                + (" ★" if b["alto_pregio"] else ""))
    col_img, col_info = st.columns([1, 3], gap="medium")
    with col_img:
        _blocco_etichetta(b)
    with col_info:
        c1, c2, c3 = st.columns(3)
        c1.markdown(f"**Tipologia:** {b.get('tipologia') or '—'} · **Formato:** "
                    f"{formato_label(b['formato'] or '', b['litri'])}  \n"
                    f"**Bottiglia:** {b['indice_lotto']} di {b['totale_lotto']}")
        c2.markdown(f"**Acquisto:** {_data_it(b['data_acquisto']) or '—'}  \n"
                    f"**Prezzo:** {_euro(b['prezzo']) if b['prezzo'] is not None else '—'}")
        c3.markdown(f"**Posizione:** {_posizione(b)}  \n**ID:** #{b['id']}")
        if b["note"]:
            st.caption(f"📝 {b['note']}")
        v = vm.valori_correnti().get(vm.chiave(b["cantina"], b["vino"], b["annata"], b["litri"]))
        if v:
            diff = ""
            if b["prezzo"]:
                d = (v["valore"] - b["prezzo"]) / b["prezzo"] * 100
                diff = f" ({'+' if d >= 0 else ''}{d:.0f}% sul prezzo pagato)"
            fonte = f" · {v['riga']['riferimento']}" if v["riga"].get("riferimento") else ""
            st.markdown(f"📈 **Valore di mercato:** {_euro(v['valore'])}{diff}{fonte} · "
                        f"aggiornato il {_data_it(v['data'])}")
        voce = fv.trova(b["cantina"], b["vino"], b["annata"], b["litri"])
        if voce and b["stato"] == "disponibile":
            fase = fv.fase_attuale(voce)
            prossima = fv.prossima_fase(voce)
            st.markdown(f"⏳ **Fase di vita:** <span style='color:{fv.COLORI_FASI[fase]};font-weight:700'>{fase}</span>"
                        f" · {fv.CONSIGLIO.get(fase, '')}"
                        + (f" · {prossima[0]} dal {prossima[1]}" if prossima else ""), unsafe_allow_html=True)
            st.markdown(fv.html_barra(voce), unsafe_allow_html=True)
            servizio = " · ".join(x for x in (f"🌡️ {voce['temperatura']}" if voce.get("temperatura") else "",
                                              f"🍷 {voce['aerazione']}" if voce.get("aerazione") else "") if x)
            if voce.get("fonte") == "Stima Claude":
                st.caption(f"🔎 Stima Claude (affidabilità {voce.get('affidabilita', 'media')}): {voce.get('nota', '')}")
            elif servizio:
                st.caption(servizio + " · fonte Viniou")

    if b["stato"] == "consumata":
        st.info(f"Consumata il {_data_it(b['data_consumo'])} · {b['occasione'] or ''}")
        if st.button("↩️ Ripristina come disponibile", key=f"rip_{bid}"):
            ripristina(bid)
            _flash("Bottiglia ripristinata tra le disponibili.")
            st.rerun()
        return

    t1, t2, t3, t5, t4 = st.tabs(["🍾 Stappa", "↔️ Sposta", "✏️ Modifica", "🏷️ Etichetta", "🗑️ Altro"])
    with t5:
        _gestisci_etichetta(b)
    with t1:
        with st.form(f"stappa_{bid}"):
            d = st.date_input("Data consumo", value=date.today(), format="DD/MM/YYYY")
            occ = st.text_input("Occasione", placeholder="es. Cena con amici, Natale…")
            if st.form_submit_button("🍾 Stappa e registra nei Consumati", type="primary"):
                consuma(bid, d, occ)
                _flash(f"Salute! {b['vino']} registrato nello storico.", "🍾")
                st.rerun()
    with t2:
        tutti = st.checkbox("Mostra anche posti di formato non compatibile", key=f"mv_all_{bid}")
        liberi = [s for s in slot_liberi() if tutti or _compatibile(b["litri"], s["tipo"])]
        if not liberi:
            st.warning("Nessun posto libero compatibile.")
        else:
            idx = st.selectbox("Nuovo posto", range(len(liberi)), format_func=lambda i: liberi[i]["label"],
                               key=f"mv_sel_{bid}")
            if st.button("Sposta qui", type="primary", key=f"mv_btn_{bid}"):
                ok, msg = assegna(bid, liberi[idx]["ripiano_id"], liberi[idx]["slot_num"])
                if ok:
                    _flash("Bottiglia spostata.", "↔️")
                    st.rerun()
                st.error(msg)
        cb1, cb2 = st.columns(2)
        if (b["ripiano_id"] or b.get("fuori_cantina")) and cb1.button("📦 Metti in Zona di stoccaggio",
                                                                       key=f"out_{bid}"):
            togli_dallo_slot(bid)
            _flash("Bottiglia spostata in Zona di stoccaggio.", "📦")
            st.rerun()
        if not b.get("fuori_cantina") and cb2.button("🚪 Porta fuori cantina", key=f"fuori_{bid}",
                                                     help="Resta tra le disponibili, nell'elenco 'Fuori cantina / da posizionare'"):
            metti_fuori(bid)
            _flash("Bottiglia portata fuori cantina (da posizionare).", "🚪")
            st.rerun()
    with t3:
        with st.form(f"mod_{bid}"):
            c0a, c0b = st.columns(2)
            ap = c0a.checkbox("Alto pregio", value=bool(b["alto_pregio"]))
            tip_att = b.get("tipologia") if b.get("tipologia") in TIPOLOGIE else "Rosso"
            tipologia = c0b.selectbox("Tipologia", TIPOLOGIE, index=TIPOLOGIE.index(tip_att))
            c1, c2 = st.columns(2)
            cantina = c1.text_input("Cantina", b["cantina"])
            vino = c2.text_input("Vino", b["vino"])
            annata = c1.text_input("Annata", b["annata"] or "")
            data_acq = c2.text_input("Data acquisto (gg/mm/aaaa o testo)", _data_it(b["data_acquisto"]))
            prezzo = c1.text_input("Prezzo € (vuoto se regalo)",
                                   "" if b["prezzo"] is None else f"{b['prezzo']:.2f}".replace(".", ","))
            formato = c2.text_input("Formato (vuoto = standard)", b["formato"] or "")
            litri = c1.number_input("Litri", value=float(b["litri"] or 0.75), min_value=0.1, step=0.125,
                                    format="%.3f")
            note = st.text_area("Note", b["note"] or "")
            tutto_lotto = st.checkbox(f"Applica a tutte le {b['totale_lotto']} bottiglie dello stesso acquisto"
                                      " ancora disponibili", value=b["totale_lotto"] > 1)
            if st.form_submit_button("💾 Salva modifiche", type="primary"):
                valori = (int(ap), cantina.strip(), vino.strip(), annata.strip(), _p_data(data_acq),
                          _p_numero(prezzo), formato.strip(), litri, note.strip(), tipologia)
                sql = """UPDATE vini_bottiglie SET alto_pregio=?, cantina=?, vino=?, annata=?,
                         data_acquisto=?, prezzo=?, formato=?, litri=?, note=?, tipologia=? """
                if tutto_lotto and b["lotto"]:
                    db.esegui(sql + "WHERE lotto=? AND stato='disponibile'", valori + (b["lotto"],))
                else:
                    db.esegui(sql + "WHERE id=?", valori + (bid,))
                _flash("Modifiche salvate.")
                st.rerun()
    with t4:
        st.write("Elimina la bottiglia dal database (solo per errori di inserimento: "
                 "per una bottiglia bevuta usa **Stappa**).")
        if st.checkbox("Confermo l'eliminazione definitiva", key=f"del_ok_{bid}"):
            if st.button("🗑️ Elimina", key=f"del_{bid}"):
                db.esegui("DELETE FROM vini_bottiglie WHERE id=?", (bid,))
                _flash("Bottiglia eliminata.", "🗑️")
                st.rerun()


@st.dialog("📍 Metti una bottiglia in questo posto", width="large")
def dialog_assegna(ripiano_id: int, slot_num: int):
    rip = db.leggi("""SELECT r.*, c.nome AS contenitore_nome FROM vini_ripiani r
                      JOIN vini_contenitori c ON c.id=r.contenitore_id WHERE r.id=?""", (ripiano_id,))
    if not rip:
        st.error("Ripiano non trovato.")
        return
    rip = rip[0]
    orient = orientamento(rip["disposizione"], slot_num)
    st.markdown(f"**{rip['contenitore_nome']} › {_nome_ripiano(rip['nome'], rip['posizione'])} › "
                f"posto {slot_num}**" + (f" · {orient} verso di te" if orient else "")
                + f" · ripiano {rip['tipo_formato']}")
    da_pos = db.leggi(SQL_FUORI) + db.leggi(SQL_STOCCAGGIO)
    if not da_pos:
        st.info("Nessuna bottiglia da sistemare: la Zona di stoccaggio e l'elenco Fuori cantina sono vuoti.")
        return
    filtro = st.text_input("🔎 Cerca", key=f"as_f_{ripiano_id}_{slot_num}")
    tutti = st.checkbox("Mostra anche formati non compatibili con il ripiano",
                        key=f"as_all_{ripiano_id}_{slot_num}")
    cand = [b for b in da_pos
            if (tutti or _compatibile(b["litri"], rip["tipo_formato"]))
            and (not filtro or filtro.lower() in etichetta(b).lower())]
    st.caption(f"{len(cand)} bottiglie da sistemare (🚪 = fuori cantina, 📦 = zona di stoccaggio)")
    if not cand:
        st.warning("Nessuna bottiglia corrisponde.")
        return
    per_id = {b["id"]: b for b in cand}
    scelta = st.selectbox("Bottiglia", list(per_id),
                          format_func=lambda i: ("🚪 " if per_id[i].get("fuori_cantina") else "📦 ")
                          + etichetta(per_id[i]),
                          key=f"as_sel_{ripiano_id}_{slot_num}")
    if st.button("📍 Assegna", type="primary", key=f"as_btn_{ripiano_id}_{slot_num}"):
        ok, msg = assegna(scelta, ripiano_id, slot_num)
        if ok:
            _flash(msg, "📍")
            st.rerun()
        st.error(msg)


@st.dialog("🍾 Bottiglia consumata")
def dialog_consuma(bid: int):
    """Scheda di consumo già pronta (si apre trascinando fuori una bottiglia che era già fuori cantina)."""
    b = _bottiglia(bid)
    if not b or b["stato"] != "disponibile":
        st.error("Bottiglia non trovata.")
        return
    ci, cx = st.columns([1, 3], gap="medium")
    with ci:
        p = et.percorso(et.leggi(b["cantina"], b["vino"], b["annata"]))
        if p:
            st.markdown(_html_immagine(p, 170), unsafe_allow_html=True)
    with cx:
        st.markdown(f"**{html.escape(etichetta(b, con_id=False))}**  \nEra: {_posizione(b)}")
        with st.form(f"consuma_{bid}"):
            d = st.date_input("Data consumo", value=date.today(), format="DD/MM/YYYY")
            occ = st.text_input("Occasione", placeholder="es. Cena con amici, Natale…")
            ok = st.form_submit_button("🍾 Registra come consumata", type="primary")
        if ok:
            consuma(bid, d, occ)
            _flash(f"Salute! {b['vino']} registrato nello Storico consumati.", "🍾")
            st.rerun()
    if st.button("↩️ No, lasciala fuori cantina", key=f"cons_no_{bid}"):
        st.rerun()


@st.dialog("🚪 Bottiglia tolta dalla cantina")
def dialog_fuori(bid: int):
    b = _bottiglia(bid)
    if not b or b["stato"] != "disponibile":
        st.error("Bottiglia non trovata.")
        return
    st.markdown(f"**{html.escape(etichetta(b, con_id=False))}**  \nEra in: {_posizione(b)}")
    SPOSTA = "↔️ Sposta in un altro ripiano"
    scelta = st.radio("Che cosa è successo a questa bottiglia?",
                      ["🍾 Consumata", SPOSTA, "🚪 Fuori cantina (da riposizionare)"], index=None,
                      key=f"fuori_sc_{bid}",
                      captions=["Va nello Storico consumati con data e occasione.",
                                "Scegli il ripiano e il posto libero dove metterla.",
                                "Resta tra le disponibili, nell'elenco 'Fuori cantina / da posizionare'."])
    destinazione = None
    if scelta == "🍾 Consumata":
        d = st.date_input("Data consumo", value=date.today(), format="DD/MM/YYYY", key=f"fuori_d_{bid}")
        occ = st.text_input("Occasione", placeholder="es. Cena con amici, Natale…", key=f"fuori_o_{bid}")
    elif scelta == SPOSTA:
        liberi = [x for x in slot_liberi() if _compatibile(b["litri"], x["tipo"])]
        if not liberi:
            st.warning("Nessun posto libero compatibile"
                       + (" (le Magnum vanno in un ripiano Magnum)." if not _is_standard(b["litri"]) else "."))
        else:
            ripiani = {r["id"]: r for r in _ripiani()}
            per_rip: dict[int, list] = {}
            for x in liberi:
                per_rip.setdefault(x["ripiano_id"], []).append(x)
            ordine = [rid for rid in ripiani if rid in per_rip]
            cr, cp = st.columns([3, 2])
            rid = cr.selectbox("Ripiano", ordine, key=f"fuori_rip_{bid}",
                               index=ordine.index(b["ripiano_id"]) if b.get("ripiano_id") in ordine else 0,
                               format_func=lambda i: f"{ripiani[i]['contenitore_nome']} › "
                                                     f"{_nome_ripiano(ripiani[i]['nome'], ripiani[i]['posizione'])}"
                                                     f" · {len(per_rip[i])} liberi")
            posti = per_rip[rid]
            k = cp.selectbox("Posto", range(len(posti)), key=f"fuori_posto_{bid}_{rid}",
                             format_func=lambda i: f"posto {posti[i]['slot_num']}"
                                                   + (f" ({orientamento(ripiani[rid]['disposizione'], posti[i]['slot_num'])})"
                                                      if orientamento(ripiani[rid]['disposizione'], posti[i]['slot_num']) else ""))
            destinazione = (rid, posti[k]["slot_num"])
    c1, c2 = st.columns(2)
    disabilita = scelta is None or (scelta == SPOSTA and destinazione is None)
    if c1.button("Conferma", type="primary", disabled=disabilita, key=f"fuori_ok_{bid}"):
        if scelta == "🍾 Consumata":
            consuma(bid, d, occ)
            _flash(f"Salute! {b['vino']} registrato nello storico.", "🍾")
        elif scelta == SPOSTA:
            ok, msg = assegna(bid, *destinazione)
            _flash(msg if not ok else f"{b['vino']} spostata nel posto {destinazione[1]}.", "↔️" if ok else "⚠️")
        else:
            metti_fuori(bid)
            _flash(f"{b['vino']} è ora fuori cantina (da posizionare).", "🚪")
        st.rerun()
    if c2.button("Annulla", key=f"fuori_no_{bid}"):
        st.rerun()


# ==========================================================================
# Sezioni
# ==========================================================================
def _kpi() -> None:
    k = db.leggi("""SELECT COUNT(*) AS tot,
                           COALESCE(SUM(prezzo),0) AS valore,
                           SUM(CASE WHEN prezzo IS NULL THEN 1 ELSE 0 END) AS senza_prezzo,
                           COALESCE(SUM(alto_pregio),0) AS pregio,
                           SUM(CASE WHEN ripiano_id IS NULL AND COALESCE(fuori_cantina,0)=0
                                    THEN 1 ELSE 0 END) AS da_pos,
                           SUM(CASE WHEN fuori_cantina=1 THEN 1 ELSE 0 END) AS fuori
                    FROM vini_bottiglie WHERE stato='disponibile'""")[0]
    tot_slot = db.leggi_valore("SELECT SUM(num_slot) FROM vini_ripiani", default=0)
    occupati = db.leggi_valore("""SELECT COUNT(*) FROM vini_bottiglie
                                  WHERE stato='disponibile' AND ripiano_id IS NOT NULL""", default=0)
    mercato = _valore_mercato_cantina()
    c = st.columns(6)
    c[0].metric("🍾 Bottiglie disponibili", k["tot"])
    c[1].metric("💶 Valore d'acquisto", _euro(k["valore"]),
                help=f"Somma dei prezzi d'acquisto noti. Escluse {k['senza_prezzo'] or 0} bottiglie "
                     "senza prezzo (regali o non indicato).")
    if mercato["coperte"]:
        perc = mercato["variazione_perc"]
        c[5].metric("📈 Valore di mercato", _euro(mercato["totale"]),
                    delta=f"{perc:+.1f}%".replace(".", ",") if perc is not None else None,
                    help=f"Valore di mercato di {mercato['coperte']} bottiglie su {k['tot']} "
                         f"(aggiornato il {_data_it(mercato['data'])}). La % confronta valore attuale e prezzo "
                         f"pagato solo per le {mercato['n_confrontabili']} bottiglie con prezzo d'acquisto. "
                         "Dettagli nella sezione 📈 Valore di mercato.")
    else:
        c[5].metric("📈 Valore di mercato", "—", help="Premi 'Aggiornamento valore di mercato' nella sezione 📈.")
    c[2].metric("★ Alto pregio", k["pregio"])
    c[3].metric("🟩 Posti liberi in cantina", tot_slot - occupati, help=f"Su {tot_slot} posti totali")
    c[4].metric("📦 Stocc. · 🚪 Fuori", f"{k['da_pos'] or 0} · {k['fuori'] or 0}",
                help="Bottiglie in Zona di stoccaggio (in cantina, senza posto) · "
                     "bottiglie Fuori cantina / da posizionare")


def _valore_mercato_cantina() -> dict:
    """Riepilogo del valore di mercato delle bottiglie disponibili."""
    correnti = vm.valori_correnti()
    out = {"totale": 0.0, "coperte": 0, "bottiglie": 0, "senza_valore": 0,
           "n_confrontabili": 0, "totale_confrontabile": 0.0, "acquisto_confrontabile": 0.0,
           "n_senza_acquisto": 0, "totale_senza_acquisto": 0.0, "prezzo_senza_valore": 0}
    date_ = []
    for b in db.leggi("SELECT cantina, vino, annata, litri, prezzo FROM vini_bottiglie WHERE stato='disponibile'"):
        out["bottiglie"] += 1
        v = correnti.get(vm.chiave(b["cantina"], b["vino"], b["annata"], b["litri"]))
        if not v:
            out["senza_valore"] += 1
            if b["prezzo"] is not None:
                out["prezzo_senza_valore"] += 1
            continue
        out["coperte"] += 1
        out["totale"] += v["valore"]
        date_.append(v["data"])
        if b["prezzo"] is not None:
            out["n_confrontabili"] += 1
            out["totale_confrontabile"] += v["valore"]
            out["acquisto_confrontabile"] += b["prezzo"]
        else:
            out["n_senza_acquisto"] += 1
            out["totale_senza_acquisto"] += v["valore"]
    out["variazione"] = out["totale_confrontabile"] - out["acquisto_confrontabile"]
    out["variazione_perc"] = (out["variazione"] / out["acquisto_confrontabile"] * 100
                              if out["acquisto_confrontabile"] else None)
    out["data"] = max(date_) if date_ else None
    return out


def _df_disponibili() -> pd.DataFrame:
    df = db.leggi_df(SQL_BOTTIGLIE + " WHERE b.stato='disponibile'")
    if df.empty:
        return df
    df["Formato"] = [formato_label(f or "", l) for f, l in zip(df["formato"], df["litri"])]
    df["Posizionata"] = df["ripiano_id"].notna()
    df["Fuori"] = df["fuori_cantina"].fillna(0).astype(int).astype(bool) & ~df["Posizionata"]
    df["Posizione"] = [_posizione(r) for r in df.to_dict("records")]
    df["Bottiglia"] = df["indice_lotto"].astype(str) + "/" + df["totale_lotto"].astype(str)
    df["Acquisto"] = df["data_acquisto"].map(_data_it)
    df["alto_pregio"] = df["alto_pregio"].astype(bool)
    df["tipologia"] = df["tipologia"].fillna("").replace("", "Altro")
    indice_fasi = fv.per_chiave()
    df["fase"] = [fv.fase_attuale(fv.trova(c, v, a, l, indice_fasi))
                  for c, v, a, l in zip(df["cantina"], df["vino"], df["annata"], df["litri"])]
    correnti = vm.valori_correnti()
    df["mercato"] = [(correnti.get(vm.chiave(c, v, a, l)) or {}).get("valore")
                     for c, v, a, l in zip(df["cantina"], df["vino"], df["annata"], df["litri"])]
    return df


FILTRI_RICERCA = {"f_cant": "Cantina", "f_vino": "Testo", "f_ann": "Annata", "f_tip": "Tipologia",
                  "f_preg": "Alto pregio", "f_fmt": "Formato", "f_pos": "Posizionamento",
                  "f_cont": "Cantinetta", "f_fase": "Fase di vita"}


def _azzera_filtri() -> None:
    for k in FILTRI_RICERCA:
        st.session_state.pop(k, None)


def sezione_cruscotto() -> None:
    df = _df_disponibili()
    if df.empty:
        st.info("La cantina è vuota. Importa il tuo Excel da **📥 Import / Export** "
                "oppure aggiungi una bottiglia da **➕ Nuova bottiglia**.")
        return
    # filtri attivi (letti prima di disegnare, per il riepilogo accanto alla sezione chiusa)
    def _valore(v):
        return ", ".join(map(str, v)) if isinstance(v, list) else str(v)
    attivi = [f"{nome}: {_valore(st.session_state[k])}" for k, nome in FILTRI_RICERCA.items()
              if st.session_state.get(k) not in (None, "", [], "Tutte")]
    # titolo fisso: se cambiasse, la sezione si richiuderebbe a ogni filtro scelto
    with st.expander("🔎 Ricerca e filtri", expanded=False):
        c1, c2, c3 = st.columns([2, 2, 1])
        f_cantina = c1.multiselect("Cantina", sorted(df["cantina"].unique(), key=str.lower), key="f_cant")
        f_vino = c2.text_input("Vino / testo libero (cerca anche nelle note)", key="f_vino")
        annate = sorted(df["annata"].fillna("").unique(), key=lambda a: (not a.isdigit(), a))
        f_annata = c3.multiselect("Annata", annate, key="f_ann")
        c4, c5, c6, c7, c8 = st.columns(5)
        f_tip = c4.multiselect("Tipologia", [t for t in TIPOLOGIE if t in set(df["tipologia"])], key="f_tip")
        f_pregio = c5.selectbox("Alto pregio", ["Tutte", "Solo alto pregio", "Escludi alto pregio"], key="f_preg")
        f_formato = c6.multiselect("Formato", sorted(df["Formato"].unique()), key="f_fmt")
        f_pos = c7.selectbox("Posizionamento", ["Tutte", "In cantinetta", "In zona di stoccaggio", FUORI], key="f_pos")
        contenitori = sorted(df["contenitore_nome"].dropna().unique())
        f_cont = c8.multiselect("Cantinetta", contenitori, key="f_cont")
        fasi_presenti = [f for f in fv.FASI + ["Oltre il declino", "Non disponibile"] if f in set(df["fase"])]
        f_fase = st.multiselect("Fase di vita", fasi_presenti, key="f_fase", placeholder="Tutte",
                                help="Gioventù = da aspettare · Maturità = si può bere · Apice = momento migliore · "
                                     "Declino = da bere presto")

    m = pd.Series(True, index=df.index)
    if f_cantina:
        m &= df["cantina"].isin(f_cantina)
    if f_vino:
        t = f_vino.lower()
        m &= (df["vino"].str.lower().str.contains(t, regex=False)
              | df["cantina"].str.lower().str.contains(t, regex=False)
              | df["note"].fillna("").str.lower().str.contains(t, regex=False))
    if f_annata:
        m &= df["annata"].isin(f_annata)
    if f_tip:
        m &= df["tipologia"].isin(f_tip)
    if f_pregio == "Solo alto pregio":
        m &= df["alto_pregio"]
    elif f_pregio == "Escludi alto pregio":
        m &= ~df["alto_pregio"]
    if f_formato:
        m &= df["Formato"].isin(f_formato)
    if f_pos == "In cantinetta":
        m &= df["Posizionata"]
    elif f_pos == "In zona di stoccaggio":
        m &= ~df["Posizionata"] & ~df["Fuori"]
    elif f_pos == FUORI:
        m &= df["Fuori"]
    if f_cont:
        m &= df["contenitore_nome"].isin(f_cont)
    if f_fase:
        m &= df["fase"].isin(f_fase)
    if attivi:
        r1, r2 = st.columns([5, 1])
        r1.caption("Filtri attivi — " + " · ".join(attivi))
        r2.button("✖ Azzera filtri", on_click=_azzera_filtri, key="f_azzera", width="stretch")
    # interruttore veloce (si somma ai filtri sopra)
    if st.session_state.get("f_solo_pregio"):
        m &= df["alto_pregio"]
    res = df[m]

    valore = res["prezzo"].sum(skipna=True)
    st.markdown(f"**{len(res)}** bottiglie trovate · valore d'acquisto {_euro(valore)}")
    t1, t2, t3 = st.columns([1.1, 1.1, 2.8])
    raggruppa = t1.toggle("Raggruppa per etichetta", value=True, key="f_group")
    t2.toggle("★ Solo alto pregio", value=False, key="f_solo_pregio",
              help="Elenca solo le bottiglie contrassegnate come alto pregio.")
    totali = t3.toggle("➕ Riga dei totali", value=False, key="f_totali",
                       help="Aggiunge in cima alla tabella una riga con i totali delle colonne di prezzo e quantità.")

    def eur(x):
        return "" if pd.isna(x) else _euro(x)

    def somma(serie):
        return serie.sum(min_count=1)

    if raggruppa:
        g = (res.groupby(["alto_pregio", "tipologia", "cantina", "vino", "annata", "Formato"], dropna=False)
             .agg(Bottiglie=("id", "count"), In_cantinetta=("Posizionata", "sum"), Fase=("fase", "first"),
                  Prezzo_medio=("prezzo", "mean"), Valore=("prezzo", somma),
                  Mercato=("mercato", "first"))
             .reset_index().sort_values(["cantina", "vino", "annata"]))
        g["Mercato_tot"] = g["Mercato"] * g["Bottiglie"]
        vista = pd.DataFrame({
            "★": g["alto_pregio"].map(lambda x: "★" if x else ""), "Tipologia": g["tipologia"],
            "Cantina": g["cantina"], "Vino": g["vino"], "Annata": g["annata"], "Formato": g["Formato"],
            "Fase": g["Fase"].replace("Non disponibile", ""), "Bottiglie": g["Bottiglie"].astype(str), "In cantinetta": g["In_cantinetta"].astype(int).astype(str),
            "Prezzo medio": g["Prezzo_medio"].map(eur), "Valore acquisto": g["Valore"].map(eur),
            "Mercato (unit.)": g["Mercato"].map(eur), "Mercato (tot.)": g["Mercato_tot"].map(eur)})
        if totali:
            riga = {c: "" for c in vista.columns}
            riga.update({"Cantina": "TOTALE", "Bottiglie": str(int(g["Bottiglie"].sum())),
                         "In cantinetta": str(int(g["In_cantinetta"].sum())),
                         "Valore acquisto": eur(g["Valore"].sum(min_count=1)),
                         "Mercato (tot.)": eur(g["Mercato_tot"].sum(min_count=1))})
            _tabella_con_totali(vista, riga)
        else:
            st.dataframe(vista, hide_index=True)
    else:
        ordinato = res.sort_values(["cantina", "vino", "annata"])
        ids = [int(x) for x in ordinato["id"]]
        vista = pd.DataFrame({
            "#": ordinato["id"].astype(str), "★": ordinato["alto_pregio"].map(lambda x: "★" if x else ""),
            "Tipologia": ordinato["tipologia"], "Cantina": ordinato["cantina"], "Vino": ordinato["vino"],
            "Annata": ordinato["annata"], "Formato": ordinato["Formato"],
            "Fase": ordinato["fase"].replace("Non disponibile", ""), "Bottiglia": ordinato["Bottiglia"],
            "Acquisto": ordinato["Acquisto"], "Prezzo": ordinato["prezzo"].map(eur),
            "Mercato": ordinato["mercato"].map(eur), "Posizione": ordinato["Posizione"],
            "Note": ordinato["note"].fillna("")})
        if totali:
            riga = {c: "" for c in vista.columns}
            riga.update({"Cantina": "TOTALE", "Bottiglia": f"{len(ordinato)} bott.",
                         "Prezzo": eur(ordinato["prezzo"].sum(min_count=1)),
                         "Mercato": eur(ordinato["mercato"].sum(min_count=1))})
            _tabella_con_totali(vista, riga)
            etich = {int(r.id): f"#{r.id} · {r.cantina} – {r.vino} {r.annata}" for r in ordinato.itertuples()}
            c1, c2 = st.columns([4, 1])
            scelta = c1.selectbox("Apri la scheda di una bottiglia", [None] + ids, key="tab_tot_apri",
                                  format_func=lambda i: "— scegli —" if i is None else etich[i])
            if scelta and c2.button("🍷 Apri scheda", type="primary", key="tab_tot_btn"):
                dialog_bottiglia(scelta)
            return
        ev = st.dataframe(vista, hide_index=True, on_select="rerun", selection_mode="single-row",
                          key="tab_bottiglie")
        bid = ids[ev.selection.rows[0]] if ev and ev.selection.rows else None
        if bid:
            if st.button(f"🍷 Apri scheda bottiglia #{bid}", type="primary"):
                dialog_bottiglia(bid)
        else:
            st.caption("Seleziona una riga per aprire la scheda (stappa, sposta, modifica).")


_COLONNE_A_DESTRA = {"Bottiglie", "In cantinetta", "Prezzo medio", "Valore acquisto", "Mercato (unit.)",
                     "Mercato (tot.)", "Prezzo", "Mercato", "#"}


def _tabella_con_totali(vista: pd.DataFrame, totali: dict, altezza: int = 560) -> None:
    """Tabella HTML con intestazione e riga TOTALE fisse in alto durante lo scorrimento."""
    e = html.escape

    def celle(valori, tag, classe=""):
        return "".join(f'<{tag} class="{classe}{" dx" if c in _COLONNE_A_DESTRA else ""}">{e(str(v))}</{tag}>'
                       for c, v in valori)
    intest = celle([(c, c) for c in vista.columns], "th")
    tot = celle([(c, totali.get(c, "")) for c in vista.columns], "td", "tot")
    corpo = "".join(f"<tr>{celle(list(zip(vista.columns, r)), 'td')}</tr>"
                    for r in vista.itertuples(index=False))
    st.markdown(f"""
<style>
.vtab {{ max-height:{altezza}px; overflow:auto; border:1px solid rgba(49,51,63,.15); border-radius:8px; }}
.vtab table {{ border-collapse:separate; border-spacing:0; width:100%; font-size:.86rem; }}
.vtab th, .vtab td {{ padding:6px 10px; border-bottom:1px solid rgba(49,51,63,.08); white-space:nowrap; text-align:left; }}
.vtab th {{ position:sticky; top:0; z-index:3; background:#f6f1ee; color:#555; font-weight:600; height:20px; }}
.vtab td.tot {{ position:sticky; top:33px; z-index:2; background:#efdfe4; font-weight:700; color:#5a1329;
               border-bottom:2px solid #7b1e3a; }}
.vtab .dx {{ text-align:right; }}
.vtab tr:hover td:not(.tot) {{ background:rgba(123,30,58,.04); }}
</style>
<div class="vtab"><table><thead><tr>{intest}</tr></thead><tbody><tr>{tot}</tr>{corpo}</tbody></table></div>
""", unsafe_allow_html=True)


def _griglia(elementi: list, per_riga: int, disegna) -> None:
    for inizio in range(0, len(elementi), per_riga):
        cols = st.columns(per_riga)
        for j, el in enumerate(elementi[inizio:inizio + per_riga]):
            with cols[j]:
                disegna(el)


def _legenda() -> None:
    tip = "".join(f'<span><span class="vq" style="background:{c}"></span>{t}</span>'
                  for t, c in COLORI_TIPOLOGIA.items())
    st.markdown(
        f'<div class="vlegenda">{tip}<span><span class="vq" style="box-shadow:0 0 0 2px #c9a227 inset;'
        'background:#f7f4f1"></span>★ Alto pregio</span><span><span class="vq" style="background:#3949ab">'
        '</span>Formato ≠ 0,75 L</span><span><span class="vq" style="background:#eef8ee;border:2px dashed #43a047">'
        '</span>Libero</span><span>◉ fondo · • collo verso di te</span></div>', unsafe_allow_html=True)


def _sezione_stoccaggio_cards(per_riga: int) -> None:
    for titolo, sql, pref in (("📦 Zona di stoccaggio", SQL_STOCCAGGIO, "st"),
                              ("🚪 Fuori cantina / da posizionare", SQL_FUORI, "fc")):
        elenco = db.leggi(sql)
        st.markdown(f'<div class="vrip">{titolo}<span class="vconta">{_html_conteggi(elenco)}'
                    f' &nbsp;{len(elenco)} bottiglie</span></div>', unsafe_allow_html=True)
        if not elenco:
            st.caption("Vuota.")
            continue

        def disegna(b, pref=pref):
            st.markdown(_html_slot(None, b), unsafe_allow_html=True)
            if st.button("Apri", key=f"open_{pref}_{b['id']}", help=etichetta(b)):
                dialog_bottiglia(b["id"])
        _griglia(elenco, per_riga, disegna)


_MAPPA_COMPONENTE = components.declare_component(
    "cantina_vinotag", path=str(Path(__file__).resolve().parent / "vini_mappa"))


def _dati_mappa(cid: int, zoom: int) -> dict:
    cont = db.leggi("SELECT nome FROM vini_contenitori WHERE id=?", (cid,))[0]["nome"]

    def comp(b: dict) -> dict:
        return {"id": b["id"], "cantina": b["cantina"], "vino": b["vino"], "annata": b["annata"] or "",
                "tipologia": b.get("tipologia") or "Altro", "alto_pregio": bool(b["alto_pregio"]),
                "litri": b["litri"] or 0.75, "formato_label": formato_label(b["formato"] or "", b["litri"])}
    bott = db.leggi("""SELECT b.* FROM vini_bottiglie b JOIN vini_ripiani r ON r.id=b.ripiano_id
                       WHERE b.stato='disponibile' AND r.contenitore_id=?""", (cid,))
    ripiani = [{"id": r["id"], "nome": _nome_ripiano(r["nome"], r["posizione"]), "posti": r["num_slot"],
                "tipo": r["tipo_formato"], "disposizione": r["disposizione"],
                "bottiglie": {str(b["slot_num"]): comp(b) for b in bott if b["ripiano_id"] == r["id"]}}
               for r in _ripiani(cid)]
    return {"contenitore": cont, "ripiani": ripiani,
            "stoccaggio": [comp(b) for b in db.leggi(SQL_STOCCAGGIO)],
            "fuori": [comp(b) for b in db.leggi(SQL_FUORI)],
            "colori": COLORI_TIPOLOGIA, "zoom": zoom, "altezza": 860}


def _gestisci_evento_mappa(ev) -> None:
    """Eventi dalla mappa interattiva (ogni evento ha un 'nonce' per non ripeterlo)."""
    if not isinstance(ev, dict) or ev.get("nonce") == st.session_state.get("_mappa_nonce"):
        return
    st.session_state["_mappa_nonce"] = ev.get("nonce")
    azione = ev.get("azione")
    if azione == "apri":
        dialog_bottiglia(int(ev["bottiglia"]))
    elif azione == "metti":
        dialog_assegna(int(ev["ripiano"]), int(ev["posto"]))
    elif azione == "sposta":
        ok, msg = sposta_o_scambia(int(ev["bottiglia"]), int(ev["ripiano"]), int(ev["posto"]))
        _flash(msg, "↔️" if ok else "⚠️")
        st.rerun()
    elif azione == "stocca":
        togli_dallo_slot(int(ev["bottiglia"]))
        _flash("Bottiglia spostata in Zona di stoccaggio.", "📦")
        st.rerun()
    elif azione == "fuori":
        dialog_fuori(int(ev["bottiglia"]))
    elif azione == "consuma":
        dialog_consuma(int(ev["bottiglia"]))


def sezione_mappa() -> None:
    contenitori = db.leggi("SELECT * FROM vini_contenitori ORDER BY ordine, nome")
    if not contenitori:
        st.info("Nessuna cantinetta configurata: creane una in **⚙️ Configura cantinette** "
                "oppure importa un Excel che contiene il foglio 'Struttura cantina'.")
        _sezione_stoccaggio_cards(7)
        return
    c1, c2, c3 = st.columns([3, 2, 1])
    per_id = {c["id"]: c for c in contenitori}
    cid = c1.selectbox("Cantinetta / scaffalatura", list(per_id), format_func=lambda i: per_id[i]["nome"],
                       key="mappa_cont")
    griglia = c3.toggle("Vista a schede", key="mappa_griglia", help="Vista compatta a schede, senza trascinamento")
    if not griglia:
        zoom = c2.slider("Dimensione bottiglie", 80, 240, 130, step=10, key="mappa_zoom")
        nomi_rip = [_nome_ripiano(r["nome"], r["posizione"]) for r in _ripiani(cid)]
        stocc = "Zona di stoccaggio"
        solo = st.segmented_control("Ripiani", nomi_rip + [stocc, FUORI], default=None, key=f"mappa_solo_{cid}",
                                    help="Clic su un ripiano per vedere solo quello; clic di nuovo per vederli tutti.")
        dati = _dati_mappa(cid, zoom)
        dati["mostra_stoccaggio"] = solo in (None, stocc)
        dati["mostra_fuori"] = solo != stocc          # con un ripiano scelto restano visibili, per metterle lì
        if solo:                                      # "Fuori cantina" = solo l'elenco delle bottiglie fuori
            dati["ripiani"] = [r for r in dati["ripiani"] if r["nome"] == solo]
        if solo == FUORI and not dati["fuori"]:
            st.info("Nessuna bottiglia fuori cantina.")
        if dati["fuori"]:
            st.caption(f"🚪 {len(dati['fuori'])} bottiglie fuori cantina / da posizionare (in alto nella mappa): "
                       "clic su una per selezionarla e poi clic sul posto dove metterla, oppure trascinala. "
                       "Trascinala fuori dalla mappa (o sulla zona 🍾) per segnarla come consumata. "
                       "Doppio clic: scheda della bottiglia.")
        ev = _MAPPA_COMPONENTE(dati=dati, key=f"mappa_dnd_{cid}", default=None)
        _gestisci_evento_mappa(ev)
        return
    per_riga = c2.slider("Posti per riga", 3, 14, 8, key="mappa_cols")
    _legenda()

    ripiani = _ripiani(cid)
    bott = {(b["ripiano_id"], b["slot_num"]): b for b in db.leggi(
        """SELECT b.* FROM vini_bottiglie b JOIN vini_ripiani r ON r.id=b.ripiano_id
           WHERE b.stato='disponibile' AND r.contenitore_id=?""", (cid,))}
    if not ripiani:
        st.warning("Questa cantinetta non ha ripiani.")
    for r in ripiani:
        presenti = [bott[(r["id"], n)] for n in range(1, r["num_slot"] + 1) if (r["id"], n) in bott]
        classe = "vrip magnum" if r["tipo_formato"] == "Magnum" else "vrip"
        dettagli = " · ".join(x for x in (r["tipo_formato"] if r["tipo_formato"] != "Standard" else "",
                                          r["disposizione"]) if x)
        st.markdown(f'<div class="{classe}">{html.escape(_nome_ripiano(r["nome"], r["posizione"]))} '
                    f'<small>· {dettagli}</small><span class="vconta">{_html_conteggi(presenti)}'
                    f' &nbsp;{len(presenti)}/{r["num_slot"]}</span></div>', unsafe_allow_html=True)

        def disegna(n, r=r):
            b = bott.get((r["id"], n))
            st.markdown(_html_slot(n, b, r), unsafe_allow_html=True)
            if b:
                if st.button("Apri", key=f"open_{r['id']}_{n}", help=etichetta(b)):
                    dialog_bottiglia(b["id"])
            elif st.button("＋ Metti", key=f"ass_{r['id']}_{n}", help="Metti qui una bottiglia dallo stoccaggio"):
                dialog_assegna(r["id"], n)
        _griglia(list(range(1, r["num_slot"] + 1)), per_riga, disegna)
    st.write("")
    _sezione_stoccaggio_cards(per_riga)


def _tabella_da_sistemare(elenco: list[dict]) -> None:
    st.dataframe(pd.DataFrame([{"#": b["id"], "★": bool(b["alto_pregio"]), "Tipologia": b.get("tipologia"),
                                "Cantina": b["cantina"], "Vino": b["vino"], "Annata": b["annata"],
                                "Formato": formato_label(b["formato"] or "", b["litri"]),
                                "Bottiglia": f"{b['indice_lotto']}/{b['totale_lotto']}"} for b in elenco]),
                 hide_index=True)


def sezione_stoccaggio() -> None:
    stocc, fuori = db.leggi(SQL_STOCCAGGIO), db.leggi(SQL_FUORI)
    da_pos = fuori + stocc
    if not da_pos:
        st.success("Nessuna bottiglia da sistemare: sono tutte in cantinetta. 👌")
        return
    st.markdown(f"**{len(stocc)}** bottiglie in 📦 Zona di stoccaggio (in cantina, senza posto numerato) · "
                f"**{len(fuori)}** 🚪 Fuori cantina / da posizionare.")
    per_id = {b["id"]: b for b in da_pos}

    def nome(i):
        return ("🚪 " if per_id[i].get("fuori_cantina") else "📦 ") + etichetta(per_id[i])

    with st.container(border=True):
        st.markdown("**Metti in cantinetta**")
        c1, c2 = st.columns(2)
        bid = c1.selectbox("Bottiglia", list(per_id), format_func=nome, key="qa_b")
        tutti = c2.checkbox("Mostra anche posti non compatibili", key="qa_all")
        liberi = [s for s in slot_liberi() if tutti or _compatibile(per_id[bid]["litri"], s["tipo"])]
        if liberi:
            idx = c2.selectbox("Posto libero", range(len(liberi)), format_func=lambda i: liberi[i]["label"],
                               key="qa_s")
            if st.button("📍 Sposta in cantinetta", type="primary", key="qa_btn"):
                ok, msg = assegna(bid, liberi[idx]["ripiano_id"], liberi[idx]["slot_num"])
                _flash(msg, "📍" if ok else "⚠️")
                st.rerun()
        else:
            c2.warning("Nessun posto libero compatibile (le Magnum richiedono un ripiano Magnum).")

    st.markdown(f"#### 🚪 Fuori cantina / da posizionare ({len(fuori)})")
    if fuori:
        _tabella_da_sistemare(fuori)
        per_f = {b["id"]: b for b in fuori}
        c1, c2, c3 = st.columns([3, 1, 1])
        sel = c1.selectbox("Bottiglia fuori cantina", list(per_f), format_func=lambda i: etichetta(per_f[i]),
                           key="fc_sel")
        if c2.button("📦 In stoccaggio", key="fc_st", help="La rimetti in cantina, nella Zona di stoccaggio"):
            togli_dallo_slot(sel)
            _flash("Bottiglia rimessa in cantina (Zona di stoccaggio).", "📦")
            st.rerun()
        if c3.button("🍾 Consumata", key="fc_cons"):
            dialog_consuma(sel)
    else:
        st.caption("Nessuna bottiglia fuori cantina. Per toglierne una dalla cantina trascinala fuori dalla mappa.")
    st.markdown(f"#### 📦 Zona di stoccaggio ({len(stocc)})")
    if stocc:
        _tabella_da_sistemare(stocc)
    else:
        st.caption("Vuota.")


def _imposta_campi_nuova(v: int, cantina: str | None = None, vino: str | None = None,
                         tipologia: str | None = None) -> None:
    """Callback: applica un suggerimento ai campi (prima che vengano ridisegnati)."""
    if cantina:
        st.session_state[f"nb_cant_{v}"] = cantina
    if vino:
        st.session_state[f"nb_vino_{v}"] = vino
    if tipologia in TIPOLOGIE:
        st.session_state[f"nb_tip_{v}"] = tipologia


def _verifica_nuovo_vino(v: int, cantina: str, vino: str, annata: str, cantine: list[str]) -> dict:
    """Controlli sul nome: cantine già presenti (somiglianza), risultati web, parere dell'Assistente AI."""
    import difflib
    out = {"chiave": (cantina, vino, annata), "simili": [], "candidati": [], "titoli": [], "ai": None,
           "errori": []}
    if cantina not in cantine:
        out["simili"] = difflib.get_close_matches(cantina, cantine, n=3, cutoff=0.72) or \
            [c for c in cantine if _norm(c) and (_norm(c) in _norm(cantina) or _norm(cantina) in _norm(c))][:3]
    try:
        out["candidati"] = et.cerca_candidati(cantina, vino, annata, n=8)
        out["titoli"] = [c["titolo"] for c in out["candidati"] if c.get("titolo")]
    except Exception as e:
        out["errori"].append(f"Ricerca immagini non riuscita: {e}")
    try:
        from . import mod_assistente as ai
        if ai.configurato():
            out["ai"] = ai.verifica_vino(cantina, vino, annata, out["titoli"], TIPOLOGIE)
    except Exception as e:
        out["errori"].append(f"Controllo con l'Assistente AI non riuscito: {e}")
    return out


def sezione_nuova() -> None:
    cantine = [r["cantina"] for r in db.leggi("SELECT DISTINCT cantina FROM vini_bottiglie ORDER BY cantina")]
    v = st.session_state.setdefault("nb_ver", 0)

    st.markdown("##### 1 · Vino")
    c1, c2, c3 = st.columns([3, 4, 1.4])
    cantina = c1.text_input("Cantina *", key=f"nb_cant_{v}",
                            help="Già presenti: " + ", ".join(cantine[:30]) if cantine else None).strip()
    vino = c2.text_input("Vino *", key=f"nb_vino_{v}", placeholder="es. Barolo DOCG Cannubi").strip()
    annata = c3.text_input("Annata", key=f"nb_ann_{v}", placeholder="2019 o S.A.").strip()

    ver = st.session_state.get("nb_verifica")
    aggiornata = bool(ver) and ver["chiave"] == (cantina, vino, annata)
    if st.button("🔎 Verifica il nome e cerca l'etichetta", disabled=not (cantina and vino),
                 type="secondary" if aggiornata else "primary"):
        with st.spinner("Controllo il nome e cerco l'etichetta sul web…"):
            st.session_state["nb_verifica"] = ver = _verifica_nuovo_vino(v, cantina, vino, annata, cantine)
        st.session_state.pop("nb_etichetta", None)
        aggiornata = True

    if aggiornata:
        with st.container(border=True):
            for e in ver["errori"]:
                st.warning(e)
            for c in ver["simili"]:
                st.button(f"✏️ In cantina hai già «{c}»: usa questo nome", key=f"nb_sim_{c}",
                          on_click=_imposta_campi_nuova, args=(v, c))
            a = ver.get("ai")
            if a:
                diverso = (a.get("cantina") or cantina).strip() != cantina or (a.get("vino") or vino).strip() != vino
                if not diverso:
                    st.success(f"✅ Nome corretto · {a.get('denominazione') or ''} · {a.get('tipologia') or ''}  \n"
                               f"{a.get('commento') or ''}")
                else:
                    st.warning(f"✏️ **Suggerimento:** {a.get('cantina')} – {a.get('vino')}"
                               + (f" ({a['denominazione']})" if a.get("denominazione") else "")
                               + f"  \n{a.get('commento') or ''}")
                    st.button("✔ Applica la correzione", type="primary", key="nb_ai_ok",
                              on_click=_imposta_campi_nuova,
                              args=(v, a.get("cantina"), a.get("vino"), a.get("tipologia")))
                if a.get("tipologia") in TIPOLOGIE and st.session_state.get(f"nb_tip_{v}") != a["tipologia"]:
                    st.button(f"Imposta tipologia: {a['tipologia']}", key="nb_ai_tip",
                              on_click=_imposta_campi_nuova, args=(v, None, None, a["tipologia"]))
                st.caption(f"Controllo eseguito con l'Assistente AI ({a.get('modello')}): verifica comunque "
                           "sull'etichetta.")
            else:
                from . import mod_assistente as ai
                if not ai.configurato():
                    st.caption("💡 Per il controllo automatico di cantina e denominazione configura la chiave "
                               "nella sezione 💬 Assistente AI. Intanto confronta il nome con i titoli dei risultati "
                               "web qui sotto.")
                if ver["titoli"]:
                    st.markdown("**Come lo chiamano sul web:**  \n" +
                                "  \n".join(f"· {html.escape(t[:90])}" for t in ver["titoli"][:5]))
            cand = ver["candidati"]
            if cand:
                st.markdown("**Etichetta**: scegli l'immagine giusta (o nessuna)")
                scelta = st.session_state.get("nb_etichetta")
                for inizio in range(0, len(cand), 8):
                    cols = st.columns(8)
                    for j, c in enumerate(cand[inizio:inizio + 8]):
                        with cols[j]:
                            st.image(c["miniatura"], width="stretch")
                            n = inizio + j
                            if st.button("✔ Scelta" if scelta == n else "Usa questa", key=f"nb_et_{n}",
                                         type="primary" if scelta == n else "secondary", width="stretch"):
                                st.session_state["nb_etichetta"] = None if scelta == n else n
                                st.rerun()
            elif not ver["errori"]:
                st.caption("Nessuna immagine trovata sul web: potrai caricarla dalla scheda della bottiglia.")
    elif cantina and vino:
        st.caption("Premi il pulsante per controllare il nome e scegliere l'etichetta (facoltativo: se salti, "
                   "l'etichetta verrà cercata in automatico).")

    st.markdown("##### 2 · Acquisto e posizione")
    with st.form(f"nuova_bottiglia_{v}"):
        c4, c5, c6 = st.columns(3)
        tipo_acq = c4.radio("Acquisto", ["Data", "Regalo", "Altro testo"], horizontal=True)
        data_acq = c5.date_input("Data acquisto", value=date.today(), format="DD/MM/YYYY")
        testo_acq = c6.text_input("Testo (se 'Altro testo')")
        c7, c8, c9 = st.columns(3)
        prezzo = c7.text_input("Prezzo unitario €", placeholder="vuoto se regalo")
        n = c8.number_input("N° bottiglie", min_value=1, max_value=120, value=1)
        fmt_idx = c9.selectbox("Formato", range(len(FORMATI_UI)), format_func=lambda i: FORMATI_UI[i][0])
        c10, c11, c12 = st.columns(3)
        dove = c10.radio("Dove la metti", ["🚪 Fuori cantina (da posizionare)", "📦 Zona di stoccaggio"],
                         help="Poi la sistemi in un posto trascinandola nella Mappa cantina.")
        fmt_altro = c11.text_input("Formato (se 'Altro…')")
        litri_altro = c11.number_input("Litri (se 'Altro…')", min_value=0.1, value=0.75, step=0.125, format="%.3f")
        pregio = c12.checkbox("★ Alto pregio")
        tip_opz = ["(automatica)"] + TIPOLOGIE
        tipologia = c12.selectbox("Tipologia", tip_opz, key=f"nb_tip_{v}")
        note = st.text_area("Note", height=70)
        if st.form_submit_button("➕ Aggiungi in cantina", type="primary"):
            if not cantina or not vino:
                st.error("Cantina e Vino sono obbligatori (in alto).")
                return
            _, fmt, litri = FORMATI_UI[fmt_idx]
            if fmt is None:
                fmt, litri = fmt_altro.strip(), float(litri_altro)
            acq = {"Data": data_acq.isoformat(), "Regalo": "regalo", "Altro testo": testo_acq.strip()}[tipo_acq]
            rec = {"alto_pregio": pregio, "cantina": cantina, "vino": vino,
                   "annata": annata, "data_acquisto": acq,
                   "prezzo": None if tipo_acq == "Regalo" else _p_numero(prezzo),
                   "n": int(n), "formato": fmt, "litri": litri, "note": note.strip(),
                   "tipologia": None if tipologia == "(automatica)" else tipologia}
            with db.connessione() as conn:
                ids = _inserisci(conn, rec)
                if dove.startswith("🚪"):
                    conn.execute(f"UPDATE vini_bottiglie SET fuori_cantina=1 WHERE id IN "
                                 f"({','.join('?' * len(ids))})", tuple(ids))
            luogo = "fuori cantina (da posizionare)" if dove.startswith("🚪") else "in Zona di stoccaggio"
            msg = f"Aggiunte {int(n)} bottiglie {luogo}: sistemale trascinandole nella Mappa."
            ver = st.session_state.get("nb_verifica")
            scelta = st.session_state.get("nb_etichetta")
            with st.spinner("Salvo l'etichetta…"):
                try:
                    if ver and ver["chiave"] == (cantina, vino, annata) and scelta is not None:
                        et.usa_candidato(cantina, vino, annata, ver["candidati"][scelta])
                        msg += " Etichetta salvata 🏷️"
                    elif et.percorso(et.leggi(cantina, vino, annata)) is None:
                        if et.recupera_automatica(cantina, vino, annata):
                            msg += " Etichetta trovata 🏷️"
                except Exception:
                    msg += " (etichetta non salvata: puoi sceglierla dalla scheda)"
            for k in ("nb_verifica", "nb_etichetta"):
                st.session_state.pop(k, None)
            st.session_state["nb_ver"] = v + 1   # svuota i campi
            _flash(msg, "➕")
            st.rerun()


def sezione_consumati() -> None:
    df = db.leggi_df("SELECT * FROM vini_bottiglie WHERE stato='consumata'")
    if df.empty:
        st.info("Nessuna bottiglia ancora consumata.")
        return
    df["anno"] = df["data_consumo"].fillna("").str[:4]
    c1, c2 = st.columns([2, 1])
    testo = c1.text_input("Cerca (cantina, vino, occasione)", key="c_txt")
    anni = sorted({a for a in df["anno"] if a.isdigit()}, reverse=True)
    anno = c2.selectbox("Anno di consumo", ["Tutti"] + anni, key="c_anno")
    if testo:
        t = testo.lower()
        df = df[df["cantina"].str.lower().str.contains(t, regex=False)
                | df["vino"].str.lower().str.contains(t, regex=False)
                | df["occasione"].fillna("").str.lower().str.contains(t, regex=False)]
    if anno != "Tutti":
        df = df[df["anno"] == anno]
    df = df.sort_values("data_consumo", ascending=False, na_position="last")
    m1, m2 = st.columns(2)
    m1.metric("Bottiglie consumate", len(df))
    m2.metric("Valore consumato", _euro(df["prezzo"].sum(skipna=True)))
    vista = pd.DataFrame({"#": df["id"], "Data consumo": df["data_consumo"].map(_data_it),
                          "Tipologia": df["tipologia"], "Cantina": df["cantina"], "Vino": df["vino"],
                          "Annata": df["annata"], "Occasione": df["occasione"], "Prezzo": df["prezzo"],
                          "Acquisto": df["data_acquisto"].map(_data_it)})
    ev = st.dataframe(vista, hide_index=True, on_select="rerun", selection_mode="single-row", key="tab_cons",
                      column_config={"Prezzo": st.column_config.NumberColumn(format="euro", step=0.01)})
    if ev and ev.selection.rows:
        bid = int(vista.iloc[ev.selection.rows[0]]["#"])
        if st.button("↩️ Ripristina la bottiglia selezionata come disponibile"):
            ripristina(bid)
            _flash("Bottiglia ripristinata (in Zona di stoccaggio).")
            st.rerun()


def sezione_configura() -> None:
    with st.expander("➕ Nuova cantinetta / scaffalatura", expanded=not db.leggi_valore(
            "SELECT COUNT(*) FROM vini_contenitori", default=0)):
        with st.form("nuovo_contenitore", clear_on_submit=True):
            c1, c2 = st.columns(2)
            nome = c1.text_input("Nome *", placeholder="es. Cantinetta Climatizzata")
            descr = c2.text_input("Descrizione")
            c3, c4, c5, c6 = st.columns(4)
            n_rip = c3.number_input("Numero di ripiani", 1, 50, 7)
            n_slot = c4.number_input("Posti per ripiano", 1, 100, 8)
            tipo = c5.selectbox("Tipo ripiani", TIPI_RIPIANO)
            dispos = c6.selectbox("Disposizione", DISPOSIZIONI,
                                  help="Testa-coda: posti dispari col fondo verso di te, pari col collo")
            st.caption("Potrai poi personalizzare ogni ripiano (posti, tipo, nome) singolarmente.")
            if st.form_submit_button("Crea", type="primary"):
                if not nome.strip():
                    st.error("Inserisci un nome.")
                else:
                    try:
                        with db.connessione() as conn:
                            ordine = conn.execute("SELECT COALESCE(MAX(ordine),0)+1 FROM vini_contenitori").fetchone()[0]
                            cid = conn.execute("INSERT INTO vini_contenitori (nome, descrizione, ordine) VALUES (?,?,?)",
                                               (nome.strip(), descr.strip(), ordine)).lastrowid
                            conn.executemany("""INSERT INTO vini_ripiani (contenitore_id, posizione, nome, num_slot,
                                                tipo_formato, disposizione) VALUES (?,?,?,?,?,?)""",
                                             [(cid, i, f"Ripiano {i}", int(n_slot), tipo, dispos)
                                              for i in range(1, int(n_rip) + 1)])
                        _flash(f"'{nome}' creata.")
                        st.rerun()
                    except sqlite3.IntegrityError:
                        st.error("Esiste già una cantinetta con questo nome.")

    for c in db.leggi("SELECT * FROM vini_contenitori ORDER BY ordine, nome"):
        ripiani = _ripiani(c["id"])
        tot = sum(r["num_slot"] for r in ripiani)
        with st.expander(f"🗄️ {c['nome']} · {len(ripiani)} ripiani · {tot} posti"):
            _configura_contenitore(c, ripiani)


def _configura_contenitore(c: dict, ripiani: list[dict]) -> None:
    cid = c["id"]
    with st.form(f"cont_{cid}"):
        c1, c2, c3 = st.columns([2, 3, 1])
        nome = c1.text_input("Nome", c["nome"])
        descr = c2.text_input("Descrizione", c["descrizione"] or "")
        ordine = c3.number_input("Ordine", value=int(c["ordine"] or 0), step=1)
        if st.form_submit_button("Salva dati cantinetta"):
            try:
                db.esegui("UPDATE vini_contenitori SET nome=?, descrizione=?, ordine=? WHERE id=?",
                          (nome.strip(), descr.strip(), int(ordine), cid))
                _flash("Salvato.")
                st.rerun()
            except sqlite3.IntegrityError:
                st.error("Nome già usato.")

    st.markdown("**Ripiani** (modifica direttamente la tabella e premi *Salva ripiani*)")
    versione = st.session_state.get(f"rip_ver_{cid}", 0)
    df = pd.DataFrame([{"id": r["id"], "Posizione": r["posizione"], "Nome": r["nome"] or "",
                        "Slot": r["num_slot"], "Tipo": r["tipo_formato"],
                        "Disposizione": r["disposizione"]} for r in ripiani],
                      columns=["id", "Posizione", "Nome", "Slot", "Tipo", "Disposizione"])
    ed = st.data_editor(df, hide_index=True, key=f"ed_{cid}_{versione}", num_rows="fixed",
                        disabled=["id"], column_config={
                            "id": st.column_config.NumberColumn("ID", width="small"),
                            "Posizione": st.column_config.NumberColumn(min_value=1, step=1),
                            "Slot": st.column_config.NumberColumn("Posti", min_value=1, max_value=200, step=1),
                            "Tipo": st.column_config.SelectboxColumn(options=TIPI_RIPIANO, required=True),
                            "Disposizione": st.column_config.SelectboxColumn(options=DISPOSIZIONI, required=True)})
    if st.button("💾 Salva ripiani", key=f"save_rip_{cid}"):
        errori = []
        for r in ed.to_dict("records"):
            max_occ = db.leggi_valore("SELECT MAX(slot_num) FROM vini_bottiglie WHERE ripiano_id=?",
                                      (r["id"],), default=0)
            if int(r["Slot"]) < max_occ:
                errori.append(f"{r['Nome'] or r['id']}: il posto {max_occ} è occupato, "
                              f"non puoi scendere a {int(r['Slot'])} posti (sposta prima la bottiglia).")
        if errori:
            for e in errori:
                st.error(e)
        else:
            with db.connessione() as conn:
                conn.executemany("""UPDATE vini_ripiani SET posizione=?, nome=?, num_slot=?, tipo_formato=?,
                                    disposizione=? WHERE id=?""",
                                 [(int(r["Posizione"]), (r["Nome"] or "").strip(), int(r["Slot"]), r["Tipo"],
                                   r["Disposizione"], r["id"]) for r in ed.to_dict("records")])
            st.session_state[f"rip_ver_{cid}"] = versione + 1
            _flash("Ripiani aggiornati.")
            st.rerun()

    c1, c2 = st.columns(2)
    with c1.popover("➕ Aggiungi ripiano"):
        with st.form(f"add_rip_{cid}", clear_on_submit=True):
            pos = (max((r["posizione"] for r in ripiani), default=0)) + 1
            nome_r = st.text_input("Nome", f"Ripiano {pos}")
            slot = st.number_input("Posti", 1, 200, 8)
            tipo = st.selectbox("Tipo", TIPI_RIPIANO)
            dispos = st.selectbox("Disposizione", DISPOSIZIONI)
            if st.form_submit_button("Aggiungi"):
                db.esegui("INSERT INTO vini_ripiani (contenitore_id, posizione, nome, num_slot, tipo_formato, "
                          "disposizione) VALUES (?,?,?,?,?,?)", (cid, pos, nome_r.strip(), int(slot), tipo, dispos))
                st.session_state[f"rip_ver_{cid}"] = versione + 1
                _flash("Ripiano aggiunto.")
                st.rerun()
    with c2.popover("🗑️ Elimina ripiano / cantinetta"):
        if ripiani:
            rid = st.selectbox("Ripiano", [r["id"] for r in ripiani], key=f"delr_{cid}",
                               format_func=lambda i: next(_nome_ripiano(r["nome"], r["posizione"])
                                                          for r in ripiani if r["id"] == i))
            if st.button("Elimina ripiano", key=f"delr_btn_{cid}"):
                with db.connessione() as conn:
                    conn.execute("UPDATE vini_bottiglie SET ripiano_id=NULL, slot_num=NULL WHERE ripiano_id=?", (rid,))
                    conn.execute("DELETE FROM vini_ripiani WHERE id=?", (rid,))
                st.session_state[f"rip_ver_{cid}"] = versione + 1
                _flash("Ripiano eliminato: le sue bottiglie sono andate in Zona di stoccaggio.")
                st.rerun()
        st.divider()
        if st.checkbox(f"Elimina l'intera '{c['nome']}'", key=f"delc_ok_{cid}"):
            if st.button("Conferma eliminazione cantinetta", key=f"delc_{cid}"):
                with db.connessione() as conn:
                    conn.execute("""UPDATE vini_bottiglie SET ripiano_id=NULL, slot_num=NULL WHERE ripiano_id IN
                                    (SELECT id FROM vini_ripiani WHERE contenitore_id=?)""", (cid,))
                    conn.execute("DELETE FROM vini_contenitori WHERE id=?", (cid,))
                _flash("Cantinetta eliminata: le bottiglie sono andate in Zona di stoccaggio.")
                st.rerun()


def sezione_import_export() -> None:
    c1, c2 = st.columns(2, gap="large")
    with c1:
        st.subheader("📤 Esporta")
        st.write("Excel aggiornato con i fogli **Disponibili** e **Consumati** (stesso formato del tuo file, "
                 "con in coda le colonne *Tipologia* e *Posizione*) e il foglio **Struttura cantina**. "
                 "Reimportandolo ottieni esattamente la stessa cantina: è anche un ottimo backup.")
        st.download_button("⬇️ Scarica Excel cantina", esporta_excel(),
                           file_name=f"Cantina_{date.today():%Y-%m-%d}.xlsx", type="primary",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    with c2:
        st.subheader("📥 Importa")
        if esito := st.session_state.get("_vini_esito_import"):
            with st.container(border=True):
                st.markdown(f"**Ultimo import:** {esito['disponibili']} disponibili · {esito['consumati']} consumate"
                            f" · {esito['posizioni']} in cantinetta · {esito['ripiani']} ripiani configurati")
                for a in esito["avvisi"]:
                    st.warning(a)
                if st.button("Chiudi riepilogo", key="imp_close"):
                    st.session_state.pop("_vini_esito_import")
                    st.rerun()
        file = st.file_uploader("File Excel (.xlsx) con fogli 'Disponibili' e 'Consumati'", type=["xlsx"],
                                key="imp_file")
        if file is None:
            return
        try:
            dati = analizza_excel(file)
        except Exception as e:  # file corrotto / formato inatteso
            st.error(f"Impossibile leggere il file: {e}")
            return
        n_d = sum(r["n"] for r in dati["disponibili"])
        n_c = sum(r["n"] for r in dati["consumati"])
        n_pos = sum(len(r.get("posizioni", [])) for r in dati["disponibili"])
        st.success(f"Trovate **{len(dati['disponibili'])}** righe disponibili (= **{n_d}** bottiglie, "
                   f"di cui **{n_pos}** con posizione) e **{len(dati['consumati'])}** righe consumate "
                   f"(= **{n_c}** bottiglie)."
                   + (f" Struttura cantina: **{len(dati['struttura'])}** ripiani." if dati["struttura"] else ""))
        for a in dati["avvisi"]:
            st.warning(a)
        esistenti = db.leggi_valore("SELECT COUNT(*) FROM vini_bottiglie", default=0)
        modo = st.radio("Modalità", ["Sostituisci tutto il contenuto", "Aggiungi alle bottiglie esistenti"],
                        key="imp_modo", help=f"Ora nel database ci sono {esistenti} bottiglie (disp. + consumate).")
        sostituisci = modo.startswith("Sostituisci")
        mantieni = False
        if sostituisci and esistenti:
            mantieni = st.checkbox("Mantieni le posizioni in cantina per i vini che restano uguali "
                                   "(stessa cantina, vino, annata, formato)", value=True, key="imp_keep")
            st.warning(f"Le {esistenti} bottiglie attuali (e lo storico) verranno sostituite dal contenuto del file.")
        conferma = st.checkbox("Ho controllato l'anteprima, procedi", key="imp_ok")
        if st.button("✅ Importa", type="primary", disabled=not conferma, key="imp_btn"):
            db.backup(f"gestionale_pre_import_{datetime.now():%Y%m%d_%H%M%S}.db")
            esito = importa(dati, sostituisci, mantieni)
            st.session_state["_vini_esito_import"] = esito
            _flash(f"Import completato: {esito['disponibili']} bottiglie disponibili, "
                   f"{esito['consumati']} consumate, {esito['posizioni']} messe al loro posto.", "📥")
            for k in ("imp_ok", "imp_file"):
                st.session_state.pop(k, None)
            st.rerun()

    if file is not None:
        st.markdown("##### Anteprima (dati normalizzati)")
        t1, t2, t3 = st.tabs(["Disponibili", "Consumati", "Struttura cantina"])
        prev = pd.DataFrame(dati["disponibili"]).drop(columns=["data_consumo", "occasione"], errors="ignore")
        if not prev.empty:
            prev["posizioni"] = prev["posizioni"].map(lambda p: "; ".join(p))
        t1.dataframe(prev, hide_index=True)
        t3.dataframe(pd.DataFrame(dati["struttura"]), hide_index=True)
        t2.dataframe(pd.DataFrame(dati["consumati"])[["cantina", "vino", "annata", "data_acquisto", "prezzo", "n",
                                                       "data_consumo", "occasione"]]
                     if dati["consumati"] else pd.DataFrame(), hide_index=True)


def _excel_valori_mercato(df: pd.DataFrame) -> bytes:
    """Tabella del valore di mercato in .xlsx, con formati euro/%, link cliccabili e riga totali."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    wb = Workbook()
    ws = wb.active
    ws.title = "Valore di mercato"
    colonne = list(df.columns)
    ws.append(colonne)
    for riga in df.itertuples(index=False):
        ws.append([None if (isinstance(v, float) and math.isnan(v)) else v for v in riga])
    n = len(df) + 1
    larghezze = {"Cantina": 26, "Vino": 40, "Annata": 8, "Formato": 14, "Bott.": 7, "Negozi": 36,
                 "Link": 12, "Note": 40, "Aggiornato": 12, "Δ %": 8}
    for j, col in enumerate(colonne, start=1):
        lettera = ws.cell(row=1, column=j).column_letter
        ws.column_dimensions[lettera].width = larghezze.get(col, 12)
        h = ws.cell(row=1, column=j)
        h.font = Font(bold=True, color="FFFFFF")
        h.fill = PatternFill("solid", fgColor="7B1E3A")
        for i in range(2, n + 1):
            c = ws.cell(row=i, column=j)
            if col.endswith("€"):
                c.number_format = '#,##0.00 "€"'
            elif col == "Δ %" and c.value is not None:
                c.value = c.value / 100
                c.number_format = "+0%;-0%;0%"
            elif col == "Link" and c.value:
                c.hyperlink, c.value, c.font = c.value, "apri", Font(color="0563C1", underline="single")
    # riga totali
    tot = n + 2
    ws.cell(row=tot, column=1, value="TOTALE").font = Font(bold=True)
    for col in ("Bott.", "Totale €"):
        j = colonne.index(col) + 1
        lettera = ws.cell(row=1, column=j).column_letter
        c = ws.cell(row=tot, column=j, value=f"=SUM({lettera}2:{lettera}{n})")
        c.font = Font(bold=True)
        if col.endswith("€"):
            c.number_format = '#,##0.00 "€"'
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{ws.cell(row=1, column=len(colonne)).column_letter}{n}"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _riepilogo_valore_mercato() -> None:
    m = _valore_mercato_cantina()
    if not m["coperte"]:
        st.info("Nessun valore di mercato ancora disponibile.")
        return

    def perc(x):
        return f"{x:+.1f}%".replace(".", ",")

    with st.container(border=True):
        st.markdown("#### 🍷 Valore di mercato totale della cantina")
        c1, c2, c3 = st.columns(3)
        c1.metric("Valore di mercato totale", _euro(m["totale"]),
                  help="Somma del valore di mercato di tutte le bottiglie disponibili per cui è stato trovato un prezzo.")
        c2.metric("Bottiglie valutate", f"{m['coperte']} su {m['bottiglie']}",
                  help="Le bottiglie non valutate non hanno offerte attendibili online (vedi colonna Note).")
        c3.metric("Ultimo aggiornamento", _data_it(m["data"]))
        if m["senza_valore"]:
            st.caption(f"⚠️ {m['senza_valore']} bottiglie senza valore di mercato non sono incluse nel totale.")

    with st.container(border=True):
        st.markdown(f"#### 💶 Bottiglie con prezzo d'acquisto ({m['n_confrontabili']})")
        if m["n_confrontabili"]:
            c1, c2, c3, c4 = st.columns(4)
            c1.metric("Prezzo pagato", _euro(m["acquisto_confrontabile"]))
            c2.metric("Valore attuale", _euro(m["totale_confrontabile"]))
            segno = "+" if m["variazione"] >= 0 else "−"
            c3.metric("Variazione €", f"{segno} {_euro(abs(m['variazione']))}")
            c4.metric("Variazione %", perc(m["variazione_perc"]))
            note = []
            if m["prezzo_senza_valore"]:
                note.append(f"{m['prezzo_senza_valore']} bottiglie con prezzo d'acquisto ma senza valore di mercato "
                            "sono escluse dal confronto")
            if m["n_senza_acquisto"]:
                note.append(f"{m['n_senza_acquisto']} bottiglie senza prezzo d'acquisto (regali o non indicato) "
                            f"valgono {_euro(m['totale_senza_acquisto'])} e non entrano nella variazione")
            if note:
                st.caption("ℹ️ " + "; ".join(note) + ".")
        else:
            st.write("Nessuna bottiglia valutata ha un prezzo d'acquisto.")


def sezione_fasi_vita() -> None:
    import altair as alt
    oggi = date.today().year
    indice = fv.per_chiave()
    righe = []
    for v in vm.vini_da_valutare():
        voce = fv.trova(v["cantina"], v["vino"], v["annata"], v["litri"], indice)
        fase = fv.fase_attuale(voce)
        righe.append({**v, "voce": voce, "fase": fase})

    conta = {f: sum(r["bottiglie"] for r in righe if r["fase"] == f) for f in fv.FASI}
    senza = sum(r["bottiglie"] for r in righe if r["voce"] is None)
    st.markdown("##### Distribuzione delle bottiglie per fase")
    cols = st.columns(5)
    for c, f in zip(cols, fv.FASI):
        c.markdown(f"<div style='border-left:6px solid {fv.COLORI_FASI[f]};padding:4px 10px'>"
                   f"<div style='font-size:1.9rem;font-weight:700'>{conta[f]}</div>"
                   f"<div style='color:#555'>{f}<br><small>{fv.CONSIGLIO[f]}</small></div></div>",
                   unsafe_allow_html=True)
    cols[4].markdown(f"<div style='border-left:6px solid #BDBDBD;padding:4px 10px'>"
                     f"<div style='font-size:1.9rem;font-weight:700'>{senza}</div>"
                     f"<div style='color:#555'>Senza dati<br><small>né Viniou né stima</small></div></div>",
                     unsafe_allow_html=True)

    c1, c2 = st.columns([3, 1])
    filtro = c1.multiselect("Mostra solo", fv.FASI + ["Oltre il declino"], key="fv_filtro",
                            placeholder="Tutte le fasi")
    ordine = c2.selectbox("Ordina per", ["Fase", "Cantina", "Fine apice"], key="fv_ordine")
    con_dati = [r for r in righe if r["voce"] and (not filtro or r["fase"] in filtro)]
    pos_fase = {f: i for i, f in enumerate(fv.FASI + ["Oltre il declino"])}

    def fine_apice(r):
        a = r["voce"]["fasi"].get("Apice")
        return a["a"] if a else 9999
    chiavi_ordine = {"Fase": lambda r: (-pos_fase.get(r["fase"], 0), fine_apice(r)),
                     "Cantina": lambda r: (r["cantina"].lower(), r["vino"].lower()),
                     "Fine apice": fine_apice}
    con_dati.sort(key=chiavi_ordine[ordine])

    if con_dati:
        dati_graf = []
        for r in con_dati:
            nome = f"{r['cantina']} – {r['vino']} {r['annata']}".strip()
            if not _is_standard(r["litri"]):
                nome += f" ({formato_label(r['formato'], r['litri'])})"
            nome += f" ×{r['bottiglie']}"
            if r["voce"].get("fonte") == "Stima Claude":
                nome += " · stima"
            for f in fv.FASI:
                x = r["voce"]["fasi"].get(f)
                if x:
                    dati_graf.append({"Vino": nome, "Fase": f, "Dal": x["da"],
                                      "Al": x["a"] + 1 + (4 if x.get("aperto") else 0),
                                      "Periodo": fv.testo_intervallo(x)})
        dg = pd.DataFrame(dati_graf)
        ordine_y = list(dict.fromkeys(dg["Vino"]))
        barre = alt.Chart(dg).mark_bar(height=14, cornerRadius=3).encode(
            x=alt.X("Dal:Q", title=None, axis=alt.Axis(format="d", tickMinStep=2),
                    scale=alt.Scale(domain=[int(dg["Dal"].min()) - 1, int(dg["Al"].max()) + 1], zero=False, nice=False)),
            x2="Al:Q",
            y=alt.Y("Vino:N", sort=ordine_y, title=None, axis=alt.Axis(labelLimit=420)),
            color=alt.Color("Fase:N", scale=alt.Scale(domain=fv.FASI, range=[fv.COLORI_FASI[f] for f in fv.FASI]),
                            legend=alt.Legend(orient="top", title=None)),
            tooltip=["Vino", "Fase", "Periodo"])
        linea = alt.Chart(pd.DataFrame({"x": [oggi + 0.5]})).mark_rule(strokeDash=[5, 4], color="#222",
                                                                      size=2).encode(x="x:Q")
        testo = alt.Chart(pd.DataFrame({"x": [oggi + 0.5], "t": ["Oggi"]})).mark_text(
            dy=-8, fontWeight="bold", align="center", baseline="bottom").encode(x="x:Q", text="t:N",
                                                                               y=alt.value(0))
        st.altair_chart((barre + linea + testo).properties(height=max(180, 26 * len(ordine_y))),
                        width="stretch")

        tabella = pd.DataFrame([{
            "Cantina": r["cantina"], "Vino": r["vino"], "Annata": r["annata"],
            "Formato": formato_label(r["formato"], r["litri"]), "Bott.": r["bottiglie"],
            "Fase attuale": r["fase"], "Consiglio": fv.CONSIGLIO.get(r["fase"], ""),
            **{f: fv.testo_intervallo(r["voce"]["fasi"].get(f)) for f in fv.FASI},
            "Temperatura": r["voce"].get("temperatura", ""), "Aerazione": r["voce"].get("aerazione", ""),
            "Fonte": r["voce"].get("fonte", "Viniou") + (f" ({r['voce'].get('affidabilita')})"
                                                          if r["voce"].get("fonte") == "Stima Claude" else ""),
            "Link": r["voce"].get("url", "")} for r in con_dati])
        st.dataframe(tabella, hide_index=True, column_config={
            "Link": st.column_config.LinkColumn(display_text="apri"),
            "Bott.": st.column_config.NumberColumn(width="small")})
    else:
        st.info("Nessun vino corrisponde al filtro.")

    mancanti = [r for r in righe if r["voce"] is None]
    if mancanti:
        with st.expander(f"⚪ {len(mancanti)} vini senza fasi di vita"):
            for r in mancanti:
                st.write(f"- {r['cantina']} – {r['vino']} {r['annata']}")
            st.caption("Non sono presenti su Viniou e non hanno ancora una stima.")
    agg = fv.carica().get("aggiornato_il")
    n_stime = sum(1 for r in righe if r["voce"] and r["voce"].get("fonte") == "Stima Claude")
    st.caption((f"Dati letti da Viniou il {_data_it(agg)} (sola lettura). Aggiornamento automatico ogni lunedì sera, dopo il valore di mercato"
                "; per farlo subito chiedi a Claude «aggiorna le fasi di vita da Viniou»." if agg else "")
               + (f" {n_stime} vini non presenti su Viniou hanno una stima di Claude basata sulle finestre di "
                  "bevibilità dei critici (indicata con «stima»)." if n_stime else ""))


URL_ATTIVITA_VALORI = "https://claude.ai/scheduled-task/trig_01AJuSrUuWHnDnPQMCeMLQoK"


def sezione_valore_mercato() -> None:
    stato = vm.stato_aggiornamenti()
    _riepilogo_valore_mercato()

    if st.button("🔄 Aggiornamento valore di mercato", type="primary", key="vm_btn"):
        vm.richiedi_aggiornamento_web()
        st.session_state["_vm_avvio"] = True
        st.rerun()
    if st.session_state.pop("_vm_avvio", False) or stato["in_attesa"]:
        st.info("🔎 Per far partire la ricerca **subito**: apri la pagina dell'attività qui sotto e premi "
                "**▶ Esegui ora** (serve il PC acceso con Chrome). In circa 10-20 minuti i nuovi prezzi "
                "compaiono qui. Se non premi nulla, la ricerca parte comunque lunedì alle 20:30.")
        st.link_button("Apri la pagina «Valore di mercato cantina» su Claude", URL_ATTIVITA_VALORI)
    st.caption("Aggiornamento automatico: ogni lunedì alle 20:30 (dal tuo PC, che deve essere acceso), "
               "se sono passati 30 giorni dall'ultimo o se hai premuto il pulsante.")

    vini = vm.vini_da_valutare()
    correnti = vm.valori_correnti()
    righe = []
    for v in vini:
        c = correnti.get(v["chiave"])
        r = c["riga"] if c else {}
        acq = v["prezzo_acquisto"]
        righe.append({
            "Cantina": v["cantina"], "Vino": v["vino"], "Annata": v["annata"],
            "Formato": formato_label(v["formato"], v["litri"]), "Bott.": v["bottiglie"],
            "Acquisto €": acq, "Mercato €": c["valore"] if c else None,
            "Min €": r.get("prezzo_min"), "Max €": r.get("prezzo_max"),
            "Δ %": ((c["valore"] - acq) / acq * 100) if c and acq else None,
            "Totale €": c["valore"] * v["bottiglie"] if c else None,
            "Negozi": r.get("riferimento"), "Link": r.get("url"), "Note": r.get("note"),
            "Aggiornato": _data_it(c["data"]) if c else "",
        })
    df = pd.DataFrame(righe)
    if not df.empty:
        numeriche = ["Acquisto €", "Mercato €", "Min €", "Max €", "Δ %", "Totale €"]
        for col in numeriche:
            df[col] = pd.to_numeric(df[col], errors="coerce")
        for col in ("Negozi", "Link", "Note"):
            df[col] = df[col].fillna("")
        st.download_button("⬇️ Scarica in Excel", _excel_valori_mercato(df),
                           file_name=f"Valore_mercato_cantina_{date.today():%Y-%m-%d}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           key="vm_xlsx", help="Per il CSV usa l'icona di download sopra la tabella.")
        vista = df.copy()
        for k in ("Acquisto €", "Mercato €", "Min €", "Max €", "Totale €"):
            vista[k] = vista[k].map(lambda x: "" if pd.isna(x) else _euro(x))
        vista["Δ %"] = vista["Δ %"].map(lambda x: "" if pd.isna(x) else f"{x:+.0f}%")
        st.dataframe(vista, hide_index=True, column_config={
            "Link": st.column_config.LinkColumn(display_text="apri"),
        })
        st.caption("Mercato = prezzo rappresentativo (mediana) delle offerte trovate da Claude nelle enoteche online "
                   "per la stessa annata e lo stesso formato; Min/Max = intervallo delle offerte.")



def _ricontrolla_etichette(barra=None) -> tuple[int, int]:
    """Sostituisce le etichette automatiche che non mostrano una sola bottiglia. -> (sbagliate, sostituite)"""
    sbagliate = et.da_ricontrollare()
    sostituite = 0
    for i, r in enumerate(sbagliate, start=1):
        if barra is not None:
            barra.progress(i / len(sbagliate), text=f"{i}/{len(sbagliate)} · {r['cantina']} – {r['vino']}")
        sostituite += et.recupera_automatica(r["cantina"], r["vino"], r["annata"])
    return len(sbagliate), sostituite


def _ricontrollo_una_volta() -> None:
    """Al primo avvio con il nuovo filtro: ricontrolla in sottofondo le etichette già scaricate."""
    if db.leggi_valore("SELECT valore FROM app_meta WHERE chiave='etichette_filtro_v2'") is not None:
        return
    db.esegui("INSERT OR REPLACE INTO app_meta (chiave, valore) VALUES ('etichette_filtro_v2', 'in corso')")

    def lavoro():
        try:
            n, ok = _ricontrolla_etichette()
            esito = f"fatto il {date.today():%d/%m/%Y}: {n} da sostituire, {ok} sostituite"
        except Exception as e:
            esito = f"errore: {e}"
        db.esegui("INSERT OR REPLACE INTO app_meta (chiave, valore) VALUES ('etichette_filtro_v2', ?)", (esito,))
    import threading
    threading.Thread(target=lavoro, daemon=True).start()


@st.cache_data(show_spinner=False, max_entries=500)
def _immagine_rifilata(percorso: str, mtime: float) -> str:
    """Toglie i margini vuoti attorno alla bottiglia (così tutte risultano alte uguali). -> base64 JPEG"""
    import base64
    import io as _io

    import numpy as np
    from PIL import Image
    img = Image.open(percorso).convert("RGB")
    a = np.asarray(img).astype(np.int16)
    angoli = np.array([a[0, 0], a[0, -1], a[-1, 0], a[-1, -1]])
    sfondo = np.median(angoli, axis=0)
    mask = np.abs(a - sfondo).sum(2) > 40
    righe = np.where(mask.sum(1) > max(2, 0.01 * img.width))[0]
    col = np.where(mask.sum(0) > max(2, 0.01 * img.height))[0]
    if len(righe) > 10 and len(col) > 5:
        m = 4
        img = img.crop((max(0, col[0] - m), max(0, righe[0] - m),
                        min(img.width, col[-1] + 1 + m), min(img.height, righe[-1] + 1 + m)))
    buf = _io.BytesIO()
    img.save(buf, "JPEG", quality=88)
    return base64.b64encode(buf.getvalue()).decode()


ALTEZZA_GALLERIA = 210


def _scheda_galleria(v: dict, registro: dict, chiave_btn: str, riga_extra: str = "") -> None:
    """Scheda di altezza fissa: bottiglia alta sempre uguale, testi su righe fisse, pulsante allineato."""
    p = et.percorso(registro.get(et.chiave(v["cantina"], v["vino"], v["annata"])))
    if p:
        dati = _immagine_rifilata(str(p), p.stat().st_mtime)
        immagine = (f'<img src="data:image/jpeg;base64,{dati}" '
                    f'style="height:100%;max-width:100%;object-fit:contain">')
    else:
        immagine = '<span style="color:#998;font-size:.9rem">🏷️ nessuna etichetta</span>'
    clamp = ("display:-webkit-box;-webkit-box-orient:vertical;overflow:hidden;"
             "text-overflow:ellipsis;line-height:1.3")
    titolo = html.escape(f"{v['cantina']} – {v['vino']} {v['annata'] or ''}")
    st.markdown(
        f'<div title="{titolo}">'
        f'<div style="height:{ALTEZZA_GALLERIA}px;display:flex;align-items:center;justify-content:center;'
        f'background:#fff;border-radius:8px;overflow:hidden;padding:6px 0">{immagine}</div>'
        f'<div style="height:6.4em;margin-top:8px;font-size:.92rem">'
        f'<div style="{clamp};-webkit-line-clamp:1;font-weight:700">{html.escape(v["cantina"])}</div>'
        f'<div style="{clamp};-webkit-line-clamp:2">{html.escape(v["vino"])}</div>'
        f'<div style="color:#7B1E3A;font-weight:600">{html.escape(str(v["annata"] or ""))}'
        + (f' · ×{v["n"]}' if v.get("n", 1) > 1 else "") + '</div>'
        + (f'<div style="{clamp};-webkit-line-clamp:1;color:#888;font-size:.8rem">{riga_extra}</div>'
           if riga_extra else "")
        + '</div></div>', unsafe_allow_html=True)
    if st.button("Apri", key=chiave_btn, width="stretch"):
        dialog_bottiglia(v["id"])


def _griglia_galleria(vini: list[dict], registro: dict, prefisso: str, extra=None) -> None:
    per_riga = 6
    for inizio in range(0, len(vini), per_riga):
        cols = st.columns(per_riga)
        for j, v in enumerate(vini[inizio:inizio + per_riga]):
            with cols[j], st.container(border=True):
                _scheda_galleria(v, registro, f"{prefisso}_{v['id']}", extra(v) if extra else "")


def _recupera_mancanti(mancanti: list[dict], etichetta_btn: str, chiave: str, contenitore) -> None:
    if mancanti and contenitore.button(etichetta_btn, type="primary", width="stretch", key=chiave):
        barra = st.progress(0.0, text="Cerco le etichette sul web…")
        trovate = 0
        for i, v in enumerate(mancanti, start=1):
            trovate += et.recupera_automatica(v["cantina"], v["vino"], v["annata"])
            barra.progress(i / len(mancanti), text=f"{i}/{len(mancanti)} · {v['cantina']} – {v['vino']}")
        _flash(f"Trovate {trovate} etichette su {len(mancanti)}.", "🏷️")
        st.rerun()


def sezione_etichette() -> None:
    IN_CANTINA, CONSUMATI = "🍷 In cantina", "🥂 Consumati"
    vista = st.segmented_control("Etichette", [IN_CANTINA, CONSUMATI], default=IN_CANTINA, key="et_vista",
                                 label_visibility="collapsed") or IN_CANTINA
    registro = et.tutte()

    def manca(v):
        return not et.percorso(registro.get(et.chiave(v["cantina"], v["vino"], v["annata"])))

    if vista == CONSUMATI:
        vini = db.leggi("""SELECT cantina, vino, annata, tipologia, MAX(id) AS id, COUNT(*) AS n,
                                  MAX(data_consumo) AS ultima,
                                  GROUP_CONCAT(NULLIF(TRIM(occasione), ''), ' · ') AS occasioni
                           FROM vini_bottiglie WHERE stato='consumata'
                           GROUP BY cantina, vino, annata ORDER BY MAX(data_consumo) DESC, cantina""")
        if not vini:
            st.info("Non hai ancora registrato bottiglie consumate. Quando ne stappi una, la sua etichetta "
                    "comparirà qui.")
            return
        mancanti = [v for v in vini if manca(v)]
        c1, c2 = st.columns([3, 1])
        c1.markdown(f"**{len(vini)}** vini bevuti ({sum(v['n'] for v in vini)} bottiglie), dal più recente. "
                    "Clic su **Apri** per la scheda.")
        _recupera_mancanti(mancanti, f"🔎 Recupera le {len(mancanti)} mancanti", "et_rec_cons", c2)
        _griglia_galleria(vini, registro, "galc",
                          lambda v: html.escape(f"🥂 {_data_it(v['ultima'])}"
                                                + (f" · {v['occasioni']}" if v.get("occasioni") else "")))
        return

    vini = db.leggi("""SELECT cantina, vino, annata, tipologia, MIN(id) AS id, COUNT(*) AS n
                       FROM vini_bottiglie WHERE stato='disponibile'
                       GROUP BY cantina, vino, annata ORDER BY cantina, vino, annata""")
    if not vini:
        st.info("Nessuna bottiglia disponibile.")
        return
    mancanti = [v for v in vini if manca(v)]
    if mancanti and et._lavoro_attivo:
        st.info("🔄 Sto cercando in sottofondo le etichette mancanti: ricarica la pagina tra un paio di minuti.")
    stato = db.leggi_valore("SELECT valore FROM app_meta WHERE chiave='etichette_filtro_v2'")
    if stato == "in corso":
        st.info("🔄 Sto sostituendo in sottofondo le etichette che mostrano astucci, casse o primi piani "
                "con foto della sola bottiglia: ricarica la pagina tra un minuto.")
    c1, c2 = st.columns([3, 1])
    c1.markdown(f"**{len(vini) - len(mancanti)}** etichette su **{len(vini)}** vini. "
                "Clic su **Apri** per vedere la scheda o cambiare l'immagine (scheda 🏷️ Etichetta). "
                "Le immagini scelte in automatico mostrano solo la bottiglia; quelle scelte da te non vengono mai cambiate.")
    if c2.button("🧹 Ricontrolla le etichette", width="stretch",
                 help="Sostituisce le immagini automatiche che non mostrano una sola bottiglia (astucci, casse, primi piani)"):
        barra = st.progress(0.0, text="Controllo le etichette…")
        n, ok = _ricontrolla_etichette(barra)
        _flash(f"Etichette da sostituire: {n} · sostituite con la sola bottiglia: {ok}"
               + (f" · {n - ok} senza una foto adatta (puoi caricarla dalla scheda)" if n - ok else ""), "🧹")
        st.rerun()
    _recupera_mancanti(mancanti, f"🔎 Recupera le {len(mancanti)} mancanti", "et_rec_disp", c2)
    _griglia_galleria(vini, registro, "gal")
    _stato_fonti()


def _stato_fonti() -> None:
    fonti = et.stato_fonti()
    if not fonti:
        return
    ko = [n for n, f in fonti.items() if f.get("esito") != "ok"]
    with st.expander("🌐 Fonti per la ricerca delle etichette" + (f" · {len(ko)} non rispondono" if ko else " · tutte ok")):
        st.caption("Le etichette mancanti vengono cercate da sole: se una fonte non risponde si usano le altre.")
        righe = []
        for nome, f in fonti.items():
            righe.append({"Fonte": nome, "Esito": "✅ risponde" if f.get("esito") == "ok" else "⚠️ non risponde",
                          "Risultati": f.get("risultati"), "Ultima prova": (f.get("quando") or "").replace("T", " "),
                          "Dettaglio": f.get("errore") or ""})
        st.dataframe(righe, hide_index=True, width="stretch")


# ==========================================================================
# Contesto per l'Assistente AI (modulo mod_assistente)
# ==========================================================================
def _assistente_ai() -> None:
    from . import mod_assistente as ai
    ai.render(titolo=False)


def contesto_ai() -> str:
    """Descrizione testuale della cantina, letta dall'Assistente AI."""
    df = _df_disponibili()
    righe = [f"# CANTINA VINI (oggi {date.today():%d/%m/%Y})"]
    if df.empty:
        return righe[0] + "\nLa cantina è vuota."
    indice_fasi = fv.per_chiave()
    righe.append(f"Bottiglie disponibili: {len(df)}. Formato riga: Tipologia | Cantina | Vino | Annata | Formato | "
                 "n. bottiglie | dove si trovano | fase di vita oggi e finestre | servizio | prezzo pagato / "
                 "valore di mercato | note")
    gruppi = df.groupby(["tipologia", "cantina", "vino", "annata", "Formato"], dropna=False, sort=True)
    for (tip, cant, vino, ann, fmt), g in gruppi:
        primo = g.iloc[0]
        voce = fv.trova(cant, vino, ann, primo["litri"], indice_fasi)
        fasi = ""
        if voce and voce.get("fasi"):
            fasi = f"{fv.fase_attuale(voce)} (" + ", ".join(
                f"{n} {f['da']}-{f['a']}{'+' if f.get('aperto') else ''}" for n, f in voce["fasi"].items()) + ")"
            if voce.get("fonte") == "Stima Claude":
                fasi += " [stima]"
        servizio = ", ".join(x for x in ((voce or {}).get("temperatura"), (voce or {}).get("aerazione")) if x)
        dove = "; ".join(sorted(set(g["Posizione"])))
        prezzi = []
        if g["prezzo"].notna().any():
            prezzi.append(f"pagato {g['prezzo'].mean():.0f}€")
        if pd.notna(primo.get("mercato")):
            prezzi.append(f"mercato {primo['mercato']:.0f}€")
        note = "; ".join(sorted({str(n) for n in g["note"].fillna("") if n}))
        stella = " ★alto pregio" if g["alto_pregio"].any() else ""
        righe.append(" | ".join(str(x) for x in (tip, cant, f"{vino}{stella}", ann or "s.a.", fmt, len(g), dove,
                                                  fasi or "fase n.d.", servizio or "-",
                                                  ", ".join(prezzi) or "-", note or "-")))
    cons = db.leggi("""SELECT cantina, vino, annata, data_consumo, occasione FROM vini_bottiglie
                       WHERE stato='consumata' ORDER BY data_consumo DESC LIMIT 25""")
    if cons:
        righe.append("\n## Ultime bottiglie consumate")
        righe += [f"{_data_it(c['data_consumo'])}: {c['cantina']} {c['vino']} {c['annata'] or ''}"
                  + (f" ({c['occasione']})" if c["occasione"] else "") for c in cons]
    righe.append("\nLegenda posizione: 'Zona di stoccaggio' = in cantina senza posto numerato; "
                 "'Fuori cantina' = fuori dal mobile, da riposizionare; nei ripiani 'fondo/collo' indica "
                 "quale parte della bottiglia è verso chi apre.")
    return "\n".join(righe)


# ==========================================================================
# Entry point del modulo
# ==========================================================================
SEZIONI = {
    "🔎 Cruscotto e ricerca": sezione_cruscotto,
    "🗄️ Mappa cantina": sezione_mappa,
    "📦 Stoccaggio e fuori cantina": sezione_stoccaggio,
    "➕ Nuova bottiglia": sezione_nuova,
    "🍾 Storico consumati": sezione_consumati,
    "📈 Valore di mercato": sezione_valore_mercato,
    "⏳ Fasi di vita": sezione_fasi_vita,
    "🏷️ Etichette": sezione_etichette,
    "💬 Assistente AI": lambda: _assistente_ai(),
    "⚙️ Configura cantinette": sezione_configura,
    "📥 Import / Export": sezione_import_export,
}


def render():
    st.markdown(CSS, unsafe_allow_html=True)
    try:
        with db.connessione() as conn:   # crea la tabella anche se l'app non è stata riavviata
            vm.init_schema(conn)
            _migra(conn)
        _ricontrollo_una_volta()
        et.recupero_in_sottofondo()
        if n := vm.importa_risultati():
            _flash(f"Importati {n} nuovi valori di mercato dalla ricerca web.", "📈")
        vm.scrivi_elenco()
    except OSError:
        pass
    _mostra_flash()
    st.title("🍷 Cantina Vini")
    # Nella Mappa i riepiloghi spariscono, per lasciare tutto lo spazio alle bottiglie
    if st.session_state.get("vini_sezione") != "🗄️ Mappa cantina":
        _kpi()
    sezione = st.radio("Sezione", list(SEZIONI), horizontal=True, key="vini_sezione",
                       label_visibility="collapsed")
    st.divider()
    SEZIONI[sezione]()
