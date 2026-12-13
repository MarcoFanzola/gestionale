"""
database.py - Gestore centrale del database SQLite e dei percorsi dell'app.

Tutti i percorsi sono calcolati a partire dalla cartella in cui si trova questo
file: l'app funziona su qualunque PC / utente Windows senza percorsi assoluti
scritti nel codice (ideale per una cartella sincronizzata con OneDrive).

API per i moduli:
    connessione()            -> context manager con commit/rollback automatico
    esegui(sql, params)      -> esegue un comando, ritorna lastrowid
    leggi(sql, params)       -> lista di dict
    leggi_df(sql, params)    -> pandas.DataFrame
    leggi_valore(sql, ...)   -> primo valore della prima riga
    percorso_relativo(p) / percorso_assoluto(rel)
"""
from __future__ import annotations

import os
import sqlite3
from contextlib import contextmanager
from datetime import date
from pathlib import Path

import pandas as pd

# --------------------------------------------------------------------------
# Percorsi (tutti relativi alla cartella del progetto)
# --------------------------------------------------------------------------
BASE_DIR = Path(__file__).resolve().parent          # cartella del codice
# Cartella dei DATI: sul PC è la stessa del codice; online (Render) è il disco
# permanente indicato dalla variabile d'ambiente GESTIONALE_DATI.
DATA_DIR = Path(os.environ.get("GESTIONALE_DATI") or BASE_DIR).resolve()
IN_CLOUD = bool(os.environ.get("GESTIONALE_CLOUD"))  # True sulla versione online
DB_PATH = DATA_DIR / "gestionale.db"
ARCHIVIO_DIR = DATA_DIR / "archivio_documenti"
INBOX_DIR = DATA_DIR / "inbox_da_mobile"
BACKUP_DIR = DATA_DIR / "backup_db"

CARTELLE = (ARCHIVIO_DIR, INBOX_DIR, BACKUP_DIR)


def assicura_cartelle() -> None:
    for cartella in CARTELLE:
        cartella.mkdir(parents=True, exist_ok=True)


def percorso_relativo(p: Path) -> str:
    """Percorso relativo alla cartella dei dati, con separatore '/'."""
    return Path(p).resolve().relative_to(DATA_DIR).as_posix()


def percorso_assoluto(rel: str) -> Path:
    return DATA_DIR / Path(rel)


# --------------------------------------------------------------------------
# Connessione
# --------------------------------------------------------------------------
def _connetti() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH, timeout=20)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    # journal_mode DELETE (non WAL): nessun file -wal/-shm lasciato accanto al
    # database, quindi OneDrive sincronizza sempre un unico file coerente.
    conn.execute("PRAGMA journal_mode = DELETE")
    conn.execute("PRAGMA synchronous = FULL")
    return conn


@contextmanager
def connessione():
    conn = _connetti()
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()


def esegui(sql: str, params: tuple | dict = ()) -> int:
    with connessione() as conn:
        cur = conn.execute(sql, params)
        return cur.lastrowid


def esegui_molti(sql: str, righe: list) -> None:
    with connessione() as conn:
        conn.executemany(sql, righe)


def leggi(sql: str, params: tuple | dict = ()) -> list[dict]:
    with connessione() as conn:
        return [dict(r) for r in conn.execute(sql, params).fetchall()]


def leggi_df(sql: str, params: tuple | dict = ()) -> pd.DataFrame:
    with connessione() as conn:
        return pd.read_sql_query(sql, conn, params=params)


def leggi_valore(sql: str, params: tuple | dict = (), default=None):
    with connessione() as conn:
        riga = conn.execute(sql, params).fetchone()
    if riga is None or riga[0] is None:
        return default
    return riga[0]


# --------------------------------------------------------------------------
# Schema "core" (condiviso da tutti i moduli)
# --------------------------------------------------------------------------
SCHEMA_CORE = """
CREATE TABLE IF NOT EXISTS app_meta (
    chiave  TEXT PRIMARY KEY,
    valore  TEXT
);

-- Archivio dei documenti smistati dall'inbox mobile.
-- I moduli futuri (es. Assicurazioni, Pratiche) possono collegare un documento
-- a un proprio record tramite riferimento_tabella / riferimento_id.
CREATE TABLE IF NOT EXISTS documenti (
    id                  INTEGER PRIMARY KEY AUTOINCREMENT,
    nome_file           TEXT NOT NULL,
    percorso_relativo   TEXT NOT NULL UNIQUE,
    categoria           TEXT NOT NULL,
    modulo_id           TEXT,
    descrizione         TEXT,
    nome_originale      TEXT,
    data_documento      TEXT,
    riferimento_tabella TEXT,
    riferimento_id      INTEGER,
    archiviato_il       TEXT NOT NULL DEFAULT (datetime('now','localtime'))
);
CREATE INDEX IF NOT EXISTS idx_documenti_categoria ON documenti(categoria);
"""


def init_core() -> None:
    assicura_cartelle()
    with connessione() as conn:
        conn.executescript(SCHEMA_CORE)


def init_modulo(funzione_init) -> None:
    """Esegue la funzione init_db(conn) di un modulo dentro una transazione."""
    with connessione() as conn:
        funzione_init(conn)


# --------------------------------------------------------------------------
# Backup
# --------------------------------------------------------------------------
def backup(nome: str | None = None) -> Path | None:
    """Copia coerente del DB (API di backup SQLite) in backup_db/."""
    if not DB_PATH.exists():
        return None
    BACKUP_DIR.mkdir(exist_ok=True)
    dest = BACKUP_DIR / (nome or f"gestionale_{date.today():%Y%m%d}.db")
    sorgente = sqlite3.connect(DB_PATH)
    destinazione = sqlite3.connect(dest)
    try:
        sorgente.backup(destinazione)
    finally:
        destinazione.close()
        sorgente.close()
    return dest


def backup_giornaliero(copie_da_tenere: int = 14) -> None:
    """Un backup al giorno (al primo avvio), conserva le ultime N copie."""
    dest = BACKUP_DIR / f"gestionale_{date.today():%Y%m%d}.db"
    if dest.exists():
        return
    backup(dest.name)
    copie = sorted(BACKUP_DIR.glob("gestionale_????????.db"))
    for vecchia in copie[:-copie_da_tenere]:
        try:
            vecchia.unlink()
        except OSError:
            pass
