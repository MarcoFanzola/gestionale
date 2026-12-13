"""
archivio_dati.py - Esporta / ripristina TUTTI i dati dell'app in un unico file .zip.

Serve per:
- trasferire i dati dal PC alla versione online (e viceversa);
- avere un backup completo scaricabile (database, etichette, fasi di vita,
  valori di mercato, documenti archiviati, inbox).
"""
from __future__ import annotations

import io
import shutil
import sqlite3
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path

import database as db

# cartelle di dati incluse nel pacchetto (relative a db.DATA_DIR)
CARTELLE = ("etichette", "fasi_vita", "valori_mercato", "archivio_documenti", "inbox_da_mobile")
NOME_DB = "gestionale.db"


def esporta() -> bytes:
    """Zip con una copia coerente del database e tutte le cartelle di dati."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        if db.DB_PATH.exists():
            with tempfile.TemporaryDirectory() as tmp:
                copia = Path(tmp) / NOME_DB
                sorgente = sqlite3.connect(db.DB_PATH)
                dest = sqlite3.connect(copia)
                with dest:
                    sorgente.backup(dest)   # copia coerente anche se l'app sta scrivendo
                sorgente.close()
                dest.close()
                z.write(copia, NOME_DB)
        for nome in CARTELLE:
            cartella = db.DATA_DIR / nome
            if not cartella.is_dir():
                continue
            for f in sorted(cartella.rglob("*")):
                if f.is_file():
                    z.write(f, f.relative_to(db.DATA_DIR).as_posix())
        z.writestr("LEGGIMI.txt", f"Dati del Gestionale personale esportati il {datetime.now():%d/%m/%Y %H:%M}.\n"
                                  "Per ripristinarli: menu Sistema > Ripristina da un file di dati.\n")
    return buf.getvalue()


def nome_file() -> str:
    return f"Gestionale_dati_{datetime.now():%Y%m%d_%H%M}.zip"


def controlla(dati: bytes) -> dict:
    """Verifica il pacchetto prima del ripristino. -> riepilogo (o ValueError)."""
    try:
        z = zipfile.ZipFile(io.BytesIO(dati))
    except zipfile.BadZipFile as e:
        raise ValueError("Il file non è un pacchetto .zip valido.") from e
    nomi = [n for n in z.namelist() if not n.endswith("/")]
    if NOME_DB not in nomi:
        raise ValueError("Nel pacchetto manca il database (gestionale.db).")
    for n in nomi:
        p = Path(n)
        if p.is_absolute() or ".." in p.parts:
            raise ValueError(f"Percorso non valido nel pacchetto: {n}")
        if n not in (NOME_DB, "LEGGIMI.txt") and p.parts[0] not in CARTELLE:
            raise ValueError(f"Contenuto inatteso nel pacchetto: {n}")
    with tempfile.TemporaryDirectory() as tmp:
        z.extract(NOME_DB, tmp)
        c = sqlite3.connect(Path(tmp) / NOME_DB)
        try:
            esito = c.execute("PRAGMA integrity_check").fetchone()[0]
            tabelle = {r[0] for r in c.execute("SELECT name FROM sqlite_master WHERE type='table'")}
            bottiglie = (c.execute("SELECT COUNT(*) FROM vini_bottiglie WHERE stato='disponibile'").fetchone()[0]
                         if "vini_bottiglie" in tabelle else 0)
        finally:
            c.close()
    if esito != "ok":
        raise ValueError(f"Il database nel pacchetto è danneggiato ({esito}).")
    return {"file": len(nomi), "bottiglie": bottiglie,
            "etichette": sum(1 for n in nomi if n.startswith("etichette/"))}


def ripristina(dati: bytes) -> Path | None:
    """Sostituisce i dati attuali con quelli del pacchetto (dopo un backup di sicurezza)."""
    controlla(dati)
    sicurezza = db.backup(f"gestionale_prima_del_ripristino_{datetime.now():%Y%m%d_%H%M%S}.db")
    z = zipfile.ZipFile(io.BytesIO(dati))
    for nome in CARTELLE:
        cartella = db.DATA_DIR / nome
        if cartella.is_dir() and any(n.startswith(nome + "/") for n in z.namelist()):
            shutil.rmtree(cartella)
    for n in z.namelist():
        if n.endswith("/") or n == "LEGGIMI.txt":
            continue
        dest = db.DATA_DIR / n
        dest.parent.mkdir(parents=True, exist_ok=True)
        with z.open(n) as src, open(dest, "wb") as out:
            shutil.copyfileobj(src, out)
    return sicurezza
