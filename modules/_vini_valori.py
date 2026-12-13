"""
Valore di mercato delle bottiglie (supporto al modulo Cantina Vini).

Fonte: ricerca web fatta da Claude. Un'attività programmata di Claude legge
valori_mercato/vini_da_valutare.json, cerca i prezzi nei negozi online e scrive
valori_mercato/risultati_AAAAMMGG_HHMM.json, che l'app importa da sola.
L'attività parte ogni lunedì sera oppure subito, quando premi il pulsante
"Aggiornamento valore di mercato" (avvio via API con il token dell'attività).

Il file inizia con "_" quindi non compare nel menu: è solo una libreria.
"""
from __future__ import annotations

import json
import shutil
import unicodedata
import urllib.error
import urllib.request
from datetime import datetime, timedelta

import database as db

CARTELLA = db.DATA_DIR / "valori_mercato"
IMPORTATI = CARTELLA / "importati"
FILE_ELENCO = CARTELLA / "vini_da_valutare.json"
FILE_RICHIESTA = CARTELLA / "richiesta.json"
FONTE_WEB = "Ricerca web"
GIORNI_AGGIORNAMENTO = 30

SCHEMA = """
CREATE TABLE IF NOT EXISTS vini_valori_mercato (
    id            INTEGER PRIMARY KEY AUTOINCREMENT,
    chiave        TEXT NOT NULL,          -- cantina|vino|annata|litri normalizzati
    cantina       TEXT, vino TEXT, annata TEXT, litri REAL,
    fonte         TEXT NOT NULL,          -- 'Ricerca web'
    prezzo        REAL,                   -- € per bottiglia del formato indicato
    prezzo_min    REAL, prezzo_max REAL,
    n_offerte     INTEGER,
    valuta        TEXT DEFAULT 'EUR',
    riferimento   TEXT,                   -- negozio/i di riferimento
    url           TEXT,
    note          TEXT,
    aggiornato_il TEXT NOT NULL
);
CREATE INDEX IF NOT EXISTS idx_valori_chiave ON vini_valori_mercato(chiave, fonte, aggiornato_il);
"""

ISTRUZIONI_FILE = (
    "Elenco dei vini disponibili in cantina da valutare. Per ogni vino scrivere un oggetto in "
    "risultati_AAAAMMGG_HHMM.json con: chiave (copiata da qui), prezzo (EUR per bottiglia del formato "
    "indicato, valore rappresentativo/mediano), prezzo_min, prezzo_max, n_offerte, riferimento (negozi), "
    "url (pagina principale consultata), note. Struttura: "
    '{"generato_il": "ISO", "fonte": "Ricerca web", "valori": [ ... ]}. Se il prezzo non si trova: '
    "prezzo null e spiegazione in note."
)


def init_schema(conn) -> None:
    conn.executescript(SCHEMA)


def _norm(s) -> str:
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode().lower()
    return "".join(ch for ch in s if ch.isalnum())


def chiave(cantina, vino, annata, litri) -> str:
    return f"{_norm(cantina)}|{_norm(vino)}|{_norm(annata)}|{round(float(litri or 0.75), 3)}"


def _ora() -> str:
    return datetime.now().isoformat(timespec="seconds")


# --------------------------------------------------------------------------
# Elenco vini e scambio file con Claude
# --------------------------------------------------------------------------
def vini_da_valutare() -> list[dict]:
    righe = db.leggi("""
        SELECT cantina, vino, COALESCE(annata,'') AS annata, COALESCE(formato,'') AS formato,
               COALESCE(litri,0.75) AS litri, COUNT(*) AS bottiglie, AVG(prezzo) AS prezzo_acquisto
        FROM vini_bottiglie WHERE stato='disponibile'
        GROUP BY cantina, vino, annata, formato, litri ORDER BY cantina, vino, annata""")
    for r in righe:
        r["chiave"] = chiave(r["cantina"], r["vino"], r["annata"], r["litri"])
        if r["prezzo_acquisto"] is not None:
            r["prezzo_acquisto"] = round(r["prezzo_acquisto"], 2)
    return righe


def scrivi_elenco() -> None:
    """Aggiorna valori_mercato/vini_da_valutare.json solo se l'elenco è cambiato."""
    CARTELLA.mkdir(exist_ok=True)
    vini = [{k: v for k, v in r.items() if k != "prezzo_acquisto"} for r in vini_da_valutare()]
    try:
        attuale = json.loads(FILE_ELENCO.read_text(encoding="utf-8")).get("vini")
    except (OSError, ValueError):
        attuale = None
    if attuale != vini:
        FILE_ELENCO.write_text(json.dumps({"aggiornato_il": _ora(), "istruzioni": ISTRUZIONI_FILE,
                                           "vini": vini}, ensure_ascii=False, indent=1), encoding="utf-8")


def richiedi_aggiornamento_web() -> None:
    scrivi_elenco()
    FILE_RICHIESTA.write_text(json.dumps({"richiesta_il": _ora()}), encoding="utf-8")


def stato_aggiornamenti() -> dict:
    ultimo_web = db.leggi_valore("SELECT MAX(aggiornato_il) FROM vini_valori_mercato WHERE fonte=?", (FONTE_WEB,))
    richiesta = None
    try:
        richiesta = json.loads(FILE_RICHIESTA.read_text(encoding="utf-8")).get("richiesta_il")
    except (OSError, ValueError):
        pass
    in_attesa = bool(richiesta and (not ultimo_web or richiesta > ultimo_web))
    return {"web": ultimo_web, "richiesta": richiesta, "in_attesa": in_attesa}


def importa_risultati() -> int:
    """Importa i file risultati_*.json scritti da Claude e li sposta in importati/."""
    if not CARTELLA.exists():
        return 0
    totale = 0
    for f in sorted(CARTELLA.glob("risultati_*.json")):
        try:
            dati = json.loads(f.read_text(encoding="utf-8"))
            quando = dati.get("generato_il") or _ora()
            fonte = dati.get("fonte") or FONTE_WEB
            righe = []
            for v in dati.get("valori", []):
                if not v.get("chiave"):
                    continue
                parti = v["chiave"].split("|")
                righe.append((v["chiave"], v.get("cantina"), v.get("vino"), v.get("annata"),
                               v.get("litri") or (float(parti[3]) if len(parti) == 4 else 0.75), fonte,
                               _num(v.get("prezzo")), _num(v.get("prezzo_min")), _num(v.get("prezzo_max")),
                               v.get("n_offerte"), v.get("valuta") or "EUR", v.get("riferimento"),
                               v.get("url"), v.get("note"), quando))
            with db.connessione() as conn:
                conn.executemany("""INSERT INTO vini_valori_mercato (chiave, cantina, vino, annata, litri, fonte,
                    prezzo, prezzo_min, prezzo_max, n_offerte, valuta, riferimento, url, note, aggiornato_il)
                    VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""", righe)
            IMPORTATI.mkdir(parents=True, exist_ok=True)
            shutil.move(str(f), str(IMPORTATI / f.name))
            totale += len(righe)
        except (OSError, ValueError, KeyError) as e:
            try:
                f.rename(f.with_suffix(".errore"))
            except OSError:
                pass
            print(f"Errore import {f.name}: {e}")
    return totale


def _num(x):
    try:
        return None if x in (None, "") else float(str(x).replace(",", "."))
    except ValueError:
        return None


# --------------------------------------------------------------------------
# Avvio immediato dell'attività programmata di Claude (API "routine fire")
# --------------------------------------------------------------------------
ROUTINE_ID_PREDEFINITO = "trig_01AJuSrUuWHnDnPQMCeMLQoK"
URL_FIRE = "https://api.anthropic.com/v1/claude_code/routines/{id}/fire"


def avvio_config() -> dict:
    righe = {r["chiave"]: r["valore"] for r in db.leggi(
        "SELECT chiave, valore FROM app_meta WHERE chiave IN ('routine_token','routine_id')")}
    return {"token": righe.get("routine_token") or "", "id": righe.get("routine_id") or ROUTINE_ID_PREDEFINITO}


def avvio_salva_config(token: str, routine_id: str) -> None:
    with db.connessione() as conn:
        for k, v in (("routine_token", token.strip()), ("routine_id", routine_id.strip() or ROUTINE_ID_PREDEFINITO)):
            conn.execute("INSERT INTO app_meta (chiave, valore) VALUES (?,?) "
                         "ON CONFLICT(chiave) DO UPDATE SET valore=excluded.valore", (k, v))


def avvia_subito(cfg: dict) -> tuple[bool, str]:
    """Avvia ora l'attività di Claude. Ritorna (ok, messaggio)."""
    if not cfg["token"]:
        return False, "token non configurato"
    corpo = json.dumps({"text": "Avvio manuale dal pulsante 'Aggiornamento valore di mercato' dell'app: "
                                "c'è una richiesta.json appena scritta, procedi con l'aggiornamento."}).encode()
    req = urllib.request.Request(URL_FIRE.format(id=cfg["id"]), data=corpo, method="POST", headers={
        "Authorization": f"Bearer {cfg['token']}", "anthropic-version": "2023-06-01",
        "Content-Type": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            risposta = json.loads(r.read().decode("utf-8") or "{}")
        return True, risposta.get("claude_code_session_url", "")
    except urllib.error.HTTPError as e:
        try:
            dettaglio = json.loads(e.read().decode("utf-8")).get("error", {}).get("message", "")
        except ValueError:
            dettaglio = ""
        spiegazioni = {401: "token non valido o di un'altra attività", 403: "account senza accesso a questa funzione",
                       404: "attività non trovata", 429: "troppi avvii nell'ultima ora, riprova più tardi",
                       400: "richiesta rifiutata (attività in pausa?)"}
        return False, f"errore {e.code}: {spiegazioni.get(e.code, dettaglio or e.reason)}"
    except Exception as e:  # rete assente, timeout
        return False, f"connessione non riuscita: {e}"


# --------------------------------------------------------------------------
# Valore corrente (combinazione delle fonti)
# --------------------------------------------------------------------------
def valori_correnti() -> dict[str, dict]:
    """Ultimo valore trovato per ogni vino (chiave)."""
    righe = db.leggi("""
        SELECT v.* FROM vini_valori_mercato v
        JOIN (SELECT chiave, MAX(aggiornato_il) AS ult FROM vini_valori_mercato
              WHERE prezzo IS NOT NULL AND fonte=? GROUP BY chiave) u
          ON u.chiave = v.chiave AND u.ult = v.aggiornato_il
        WHERE v.prezzo IS NOT NULL AND v.fonte=?""", (FONTE_WEB, FONTE_WEB))
    return {r["chiave"]: {"valore": round(r["prezzo"], 2), "riga": r, "data": r["aggiornato_il"]} for r in righe}


def da_aggiornare() -> bool:
    ult = stato_aggiornamenti()["web"]
    return not ult or datetime.fromisoformat(ult) < datetime.now() - timedelta(days=GIORNI_AGGIORNAMENTO)
