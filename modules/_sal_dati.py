"""
Salute - dati delle analisi del sangue
======================================
- Catalogo degli esami (nome e unità del tuo riepilogo), con i nomi con cui li scrivono i laboratori (alias).
- Prelievi (una data = una colonna del riepilogo) e risultati.
- Import del riepilogo Excel storico, lettura dei referti PDF con l'AI, conversione delle unità di misura.
"""
from __future__ import annotations

import io
import json
import re
from datetime import date, datetime

import openpyxl
import pandas as pd

import database as db

SCHEMA = """
CREATE TABLE IF NOT EXISTS sal_esami (
    id        INTEGER PRIMARY KEY AUTOINCREMENT,
    nome      TEXT NOT NULL,
    unita     TEXT DEFAULT '',
    gruppo    TEXT,
    ordine    REAL,
    rif_min   REAL,
    rif_max   REAL,
    rif_testo TEXT,
    UNIQUE(nome, unita)
);
CREATE TABLE IF NOT EXISTS sal_alias (
    nome_referto TEXT NOT NULL,       -- nome normalizzato come lo scrive il laboratorio
    unita_referto TEXT DEFAULT '',
    esame_id     INTEGER NOT NULL REFERENCES sal_esami(id) ON DELETE CASCADE,
    fattore      REAL DEFAULT 1,      -- valore_riepilogo = valore_referto * fattore
    PRIMARY KEY (nome_referto, unita_referto)
);
CREATE TABLE IF NOT EXISTS sal_prelievi (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    data        TEXT NOT NULL UNIQUE,
    laboratorio TEXT,
    note        TEXT,
    nome_file   TEXT,
    percorso    TEXT
);
CREATE TABLE IF NOT EXISTS sal_risultati (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    prelievo_id INTEGER NOT NULL REFERENCES sal_prelievi(id) ON DELETE CASCADE,
    esame_id    INTEGER NOT NULL REFERENCES sal_esami(id) ON DELETE CASCADE,
    valore      REAL,               -- numero nell'unità del riepilogo (NULL se solo testo, es. "< 0,30")
    testo       TEXT,               -- come va mostrato (es. "4,76", "< 0,30", "AB")
    fuori       INTEGER,            -- 1 = segnalato fuori dai valori di riferimento
    rif_testo   TEXT,
    UNIQUE(prelievo_id, esame_id)
);
"""

GRUPPI = [
    ("Emocromo", r"globuli|^emoglobina$|^emoglobina |hct|ematocrito|^mcv|^mch|rdw|piastrin|^mpv"),
    ("Formula leucocitaria", r"neutrofili|linfociti|monociti|eosinofili|basofili"),
    ("Glicemia e diabete", r"glicemia|glucosio|insulin|hba1c|glicat|glicosilat"),
    ("Reni", r"azotemia|urea|uricemia|acido urico|creatinin|gfr"),
    ("Lipidi", r"colesterol|triglicerid"),
    ("Fegato", r"bilirubin|got|gpt|transaminasi|ggt|gamma|fosfatasi"),
    ("Sali minerali e ferro", r"sideremia|^ferro|ferritin|calc|clor|sodi|potass|magnes|fosfor"),
    ("Infiammazione", r"v\.e\.s|^ves|prima ora|seconda ora|katz|p\.c\.r|pcr|proteina c"),
    ("Vitamine", r"acido folico|folat|vitamina|omocistein|b12"),
    ("Tiroide", r"tsh|t3|t4|tireo"),
    ("Ormoni", r"cortisol|^lh$|^fsh$|estradiol|prolattin|testoster|dht|diidro|dhea|somatomedin|igf"),
    ("Gruppo sanguigno", r"gruppo|rh|cde"),
]
ORDINE_GRUPPI = [g for g, _ in GRUPPI] + ["Altro"]

# conversioni note tra unità (normalizzate): valore_in_b = valore_in_a * fattore
CONVERSIONI = {
    ("g/l", "g/dl"): 0.1, ("g/dl", "g/l"): 10, ("mg/l", "mg/dl"): 0.1, ("mg/dl", "mg/l"): 10,
    ("µg/l", "ng/ml"): 1, ("ng/ml", "µg/l"): 1, ("µg/dl", "ug/dl"): 1,
}


def init_db(conn):
    conn.executescript(SCHEMA)


def gruppo_di(nome: str) -> str:
    t = nome.strip().lower()
    for g, rx in GRUPPI:
        if re.search(rx, t):
            return g
    return "Altro"


def norm_nome(nome: str) -> str:
    t = re.sub(r"\(pig\)|\s+", " ", str(nome).lower()).strip()
    return re.sub(r"[^\w%/().,^ ]", "", t)


def norm_unita(u: str | None) -> str:
    """Rende confrontabili le unità: µ/μ/u/micro, UI/U, 10^3/µL = G/l, 10^6/µL = T/l…"""
    if not u:
        return ""
    t = str(u).strip().lower().replace(" ", "").replace("μ", "µ")
    t = t.replace("micromol", "µmol").replace("mcg", "µg")
    t = re.sub(r"^[x×*]", "", t)                          # x10^3/µl -> 10^3/µl
    t = re.sub(r"10(?:e|\*|\*\*|\^)?([369])", r"10^\1", t)  # 10e3, 10*3, 103 -> 10^3
    t = t.replace("mm3", "µl").replace("mm³", "µl").replace("/ul", "/µl")   # 1 mm³ = 1 µl
    t = re.sub(r"^gr/", "g/", t).replace("mgr/", "mg/")   # gr/dl -> g/dl
    t = t.replace("meq/l", "mmol/l")                      # Na, K, Cl: 1 mEq/l = 1 mmol/l
    if t[:1] == "u" and t[1:2] in ("g", "m", "l", "i", "u"):
        t = "µ" + t[1:]                                  # ug/l, umol/l, uU/ml -> µ…
    t = re.sub(r"(?<=[µm])(ui|ul|u)(?=/)", "u", t)       # µUI/ml, µUl/ml, mUI/ml -> µu/ml, mu/ml
    t = {"10^3/µl": "g/l", "10^9/l": "g/l", "10^6/µl": "t/l", "10^12/l": "t/l", "mila/µl": "g/l",
         "migl/µl": "g/l", "mil/µl": "t/l", "milioni/µl": "t/l",
         "ml/min/1,73m²": "ml/min/1,73mq", "ml/min/1.73m2": "ml/min/1,73mq"}.get(t, t)
    return t


def fattore(unita_da: str, unita_a: str) -> float | None:
    a, b = norm_unita(unita_da), norm_unita(unita_a)
    if a == b or not a or not b:
        return 1.0
    return CONVERSIONI.get((a, b))


def _numero(x) -> float | None:
    if x is None or x == "":
        return None
    if isinstance(x, (int, float)):
        return float(x)
    s = str(x).strip().replace(" ", "")
    if re.fullmatch(r"-?\d+([.,]\d+)?", s):
        return float(s.replace(",", "."))
    return None


def formatta(v: float | None, testo: str | None = None) -> str:
    if testo and _numero(testo) is None:
        return testo
    if v is None:
        return testo or ""
    s = f"{v:.3f}".rstrip("0").rstrip(".")
    return s.replace(".", ",")


# --------------------------------------------------------------------------
# Lettura
# --------------------------------------------------------------------------
def esami() -> pd.DataFrame:
    return db.leggi_df("SELECT * FROM sal_esami ORDER BY ordine, id")


def prelievi() -> pd.DataFrame:
    df = db.leggi_df("""SELECT p.*, (SELECT COUNT(*) FROM sal_risultati r WHERE r.prelievo_id = p.id) AS n
                        FROM sal_prelievi p ORDER BY data""")
    if not df.empty:
        df["data_d"] = pd.to_datetime(df["data"]).dt.date
    return df


def risultati() -> pd.DataFrame:
    return db.leggi_df("""SELECT r.*, p.data FROM sal_risultati r JOIN sal_prelievi p ON p.id = r.prelievo_id""")


def fuori_range(valore: float | None, es: dict, segnalato) -> bool:
    if segnalato == 1:
        return True
    if valore is None:
        return False
    lo, hi = es.get("rif_min"), es.get("rif_max")
    return bool((lo is not None and not pd.isna(lo) and valore < lo) or (hi is not None and not pd.isna(hi) and valore > hi))


# --------------------------------------------------------------------------
# Scrittura
# --------------------------------------------------------------------------
def _esame_id(conn, nome: str, unita: str, ordine: float | None = None, gruppo: str | None = None) -> int:
    r = conn.execute("SELECT id FROM sal_esami WHERE nome = ? AND unita = ?", (nome, unita or "")).fetchone()
    if r:
        return r[0]
    if ordine is None:
        ordine = (conn.execute("SELECT MAX(ordine) FROM sal_esami").fetchone()[0] or 0) + 1
    return conn.execute("INSERT INTO sal_esami (nome, unita, gruppo, ordine) VALUES (?,?,?,?)",
                        (nome, unita or "", gruppo or gruppo_di(nome), ordine)).lastrowid


def _prelievo_id(conn, giorno: str, laboratorio: str | None = None) -> int:
    r = conn.execute("SELECT id FROM sal_prelievi WHERE data = ?", (giorno,)).fetchone()
    if r:
        if laboratorio:
            conn.execute("UPDATE sal_prelievi SET laboratorio = COALESCE(laboratorio, ?) WHERE id = ?",
                         (laboratorio, r[0]))
        return r[0]
    return conn.execute("INSERT INTO sal_prelievi (data, laboratorio) VALUES (?,?)", (giorno, laboratorio)).lastrowid


def _scrivi(conn, pid: int, eid: int, valore, testo, fuori=None, rif_testo=None) -> None:
    conn.execute("""INSERT INTO sal_risultati (prelievo_id, esame_id, valore, testo, fuori, rif_testo)
                    VALUES (?,?,?,?,?,?)
                    ON CONFLICT(prelievo_id, esame_id) DO UPDATE SET valore=excluded.valore, testo=excluded.testo,
                        fuori=excluded.fuori, rif_testo=COALESCE(excluded.rif_testo, sal_risultati.rif_testo)""",
                 (pid, eid, valore, testo, fuori, rif_testo))


# --------------------------------------------------------------------------
# Import del riepilogo Excel (righe = esami, colonne = date)
# --------------------------------------------------------------------------
def leggi_riepilogo_excel(contenuto: bytes) -> dict:
    wb = openpyxl.load_workbook(io.BytesIO(contenuto), data_only=True)
    ws = wb.active
    riga_date, col_date = None, {}
    for r in range(1, 6):
        trovate = {c: ws.cell(r, c).value for c in range(1, ws.max_column + 1)
                   if isinstance(ws.cell(r, c).value, (datetime, date))}
        if len(trovate) >= 1:
            riga_date, col_date = r, {c: (v.date() if isinstance(v, datetime) else v) for c, v in trovate.items()}
            break
    if not riga_date:
        raise ValueError("Non trovo la riga con le date dei prelievi.")
    c_nome, c_um = 1, 2
    righe, intestazione = [], None
    for r in range(riga_date + 1, ws.max_row + 1):
        nome = ws.cell(r, c_nome).value
        if nome is None or not str(nome).strip():
            intestazione = None
            continue
        nome = re.sub(r"\s+", " ", str(nome)).strip()
        um = str(ws.cell(r, c_um).value or "").strip()
        valori = {d: ws.cell(r, c).value for c, d in col_date.items()
                  if ws.cell(r, c).value is not None and str(ws.cell(r, c).value).strip() != ""}
        if not um and not valori:
            intestazione = nome            # es. BILIRUBINEMIA, TRANSAMINASI, V.E.S.
            continue
        if intestazione and re.match(r"(prima|seconda|terza|1a|2a)\b", nome.lower()):
            nome = f"{intestazione} {nome.lower()}"       # "Prima ora" -> "V.E.S. prima ora"
        righe.append({"nome": nome, "unita": um, "valori": valori, "gruppo_titolo": intestazione})
    return {"date": sorted(col_date.values()), "righe": righe}


def importa_riepilogo(dati: dict) -> tuple[int, int]:
    """Crea esami, prelievi e risultati. Ritorna (esami, valori)."""
    n_val = 0
    with db.connessione() as conn:
        base = (conn.execute("SELECT MAX(ordine) FROM sal_esami").fetchone()[0] or 0)
        pid = {d: _prelievo_id(conn, d.isoformat()) for d in dati["date"]}
        for i, r in enumerate(dati["righe"]):
            gruppo = gruppo_di(r["gruppo_titolo"] or r["nome"]) if gruppo_di(r["nome"]) == "Altro" else gruppo_di(r["nome"])
            eid = _esame_id(conn, r["nome"], r["unita"], base + i + 1, gruppo)
            conn.execute("INSERT OR IGNORE INTO sal_alias (nome_referto, unita_referto, esame_id, fattore) "
                         "VALUES (?,?,?,1)", (norm_nome(r["nome"]), norm_unita(r["unita"]), eid))
            for d, v in r["valori"].items():
                if isinstance(v, str) and set(v.strip()) <= {"#"}:
                    continue
                num = _numero(v)
                testo = formatta(num) if num is not None else re.sub(r"\s+", " ", str(v)).strip()
                _scrivi(conn, pid[d], eid, num, testo)
                n_val += 1
    return len(dati["righe"]), n_val


# --------------------------------------------------------------------------
# Lettura di un referto PDF con l'AI
# --------------------------------------------------------------------------
def istruzioni_referto(catalogo: pd.DataFrame) -> str:
    elenco = "\n".join(f"- {r['nome']} | {r['unita'] or '-'}" for _, r in catalogo.iterrows()) or "(vuoto)"
    return f"""Sei un medico di laboratorio. Ricevi il referto di un prelievo del sangue (anche di più pagine).
Estrai TUTTI i risultati numerici o testuali degli esami e rispondi SOLO con un oggetto JSON valido:
{{
  "data_prelievo": "AAAA-MM-GG" (data del prelievo o di accettazione, non quella di stampa),
  "laboratorio": "nome del laboratorio o del centro",
  "risultati": [
    {{"nome": "nome dell'esame come scritto nel referto",
      "valore": numero (punto decimale) oppure null se il risultato non è un numero puro,
      "testo": "il risultato come stampato (es. '4,76', '< 0,60', 'AB', 'POSITIVO')",
      "unita": "unità di misura come stampata",
      "rif_min": numero o null, "rif_max": numero o null,
      "rif_testo": "valori di riferimento in breve, come stampati",
      "fuori_range": true se il referto lo segnala (frecce, asterischi, grassetto) o se il valore è fuori
                     dai riferimenti, altrimenti false,
      "esame_catalogo": il nome ESATTO dell'esame corrispondente nel catalogo qui sotto, oppure null se
                        nel catalogo non c'è un esame equivalente}}
  ]
}}
Regole:
- Un esame del catalogo può avere un nome diverso nel referto (es. "Leucociti" = "GLOBULI BIANCHI",
  "Glucosio" = "GLICEMIA", "Ferro" = "SIDEREMIA", "VES" = "V.E.S. prima ora"). Abbina solo se è lo stesso esame.
- Se un esame compare in due unità (es. emoglobina glicata in % e in mmol/mol) crea due righe distinte.
- Non convertire le unità: riporta valori e unità come nel referto.
- Ignora metodi, materiali, note e intestazioni.

CATALOGO DEGLI ESAMI (nome | unità):
{elenco}
"""


def abbina(estratti: list[dict], catalogo: pd.DataFrame) -> pd.DataFrame:
    """Per ogni risultato letto propone l'esame del riepilogo e il fattore di conversione dell'unità."""
    per_nome: dict[str, list] = {}
    for _, r in catalogo.iterrows():
        per_nome.setdefault(r["nome"].strip().lower(), []).append(r)
    alias = {(a["nome_referto"], a["unita_referto"]): a for a in db.leggi("SELECT * FROM sal_alias")}
    alias_nome = {}
    for a in alias.values():
        alias_nome.setdefault(a["nome_referto"], a)
    per_id = {int(r["id"]): r for _, r in catalogo.iterrows()}
    righe = []
    for x in estratti:
        nome, um = str(x.get("nome") or "").strip(), str(x.get("unita") or "").strip()
        if not nome:
            continue
        es = None
        a = alias.get((norm_nome(nome), norm_unita(um))) or alias_nome.get(norm_nome(nome))
        if a and a["esame_id"] in per_id:
            es = per_id[a["esame_id"]]
        elif x.get("esame_catalogo") and str(x["esame_catalogo"]).strip().lower() in per_nome:
            candidati = per_nome[str(x["esame_catalogo"]).strip().lower()]      # es. HbA1c in % e in mmol/mol
            es = next((c for c in candidati if fattore(um, c["unita"]) is not None), candidati[0])
        f = fattore(um, es["unita"]) if es is not None else 1.0
        righe.append({
            "Includi": True, "Nel referto": nome, "Risultato": x.get("testo") or formatta(_numero(x.get("valore"))),
            "Unità referto": um,
            "Esame nel riepilogo": f"{es['nome']} | {es['unita']}" if es is not None else "➕ Nuovo esame",
            "Fattore": f, "valore": _numero(x.get("valore")), "rif_min": _numero(x.get("rif_min")),
            "rif_max": _numero(x.get("rif_max")), "rif_testo": x.get("rif_testo") or "",
            "fuori": bool(x.get("fuori_range")),
            "Controlla": "" if f is not None else "⚠️ unità diversa: indica il fattore"})
    return pd.DataFrame(righe)


def converti(r) -> tuple[float | None, str]:
    """Valore e testo del referto portati nell'unità del riepilogo (es. 148 g/l -> 14,8; "< 0,60" mg/L -> "< 0,06")."""
    f = r["Fattore"]
    f = 1.0 if f is None or pd.isna(f) else float(f)
    v = r["valore"] * f if r["valore"] is not None and not pd.isna(r["valore"]) else None
    testo = r["Risultato"] if isinstance(r["Risultato"], str) else ""
    if v is not None:
        return v, formatta(round(v, 4))
    if f != 1:
        m = re.match(r"^\s*([<>≤≥]=?)\s*([\d.,]+)\s*$", testo)
        if m:
            testo = f"{m.group(1)} {formatta(round(float(m.group(2).replace(',', '.')) * f, 4))}"
    return None, testo.strip()


def _norm_testo(t) -> str:
    return re.sub(r"\s+", "", str(t or "")).replace(".", ",").lower()


def confronta(tab: pd.DataFrame, giorno: str, catalogo: pd.DataFrame) -> pd.DataFrame:
    """Aggiunge il confronto con i valori già nel riepilogo per quella data: ✅ uguale, ⚠️ diverso, ➕ mancante."""
    tab = tab.copy()
    chiave = {f"{r['nome']} | {r['unita']}": int(r["id"]) for _, r in catalogo.iterrows()}
    gia = db.leggi_df("""SELECT r.esame_id, r.valore, r.testo FROM sal_risultati r JOIN sal_prelievi p
                         ON p.id = r.prelievo_id WHERE p.data = ?""", (giorno,))
    gia = {int(r["esame_id"]): r for _, r in gia.iterrows()}
    nel, nuovo, esito, usa = [], [], [], []
    for _, r in tab.iterrows():
        v, testo = converti(r)
        nuovo.append(testo)
        eid = chiave.get(r["Esame nel riepilogo"])
        g = gia.get(eid) if eid else None
        if g is None:
            nel.append("")
            esito.append("➕ nuovo esame" if r["Esame nel riepilogo"] == "➕ Nuovo esame" else "➕ mancava")
            usa.append("Referto")
            continue
        nel.append(g["testo"] or "")
        if v is not None and pd.notna(g["valore"]):
            uguale = abs(v - g["valore"]) <= max(abs(g["valore"]) * 0.005, 0.0051)
        else:
            uguale = _norm_testo(testo) == _norm_testo(g["testo"])
        esito.append("✅ uguale" if uguale else "⚠️ diverso")
        usa.append("Referto")
    tab["Nel riepilogo"], tab["Dal referto"], tab["Esito"], tab["Usa"] = nel, nuovo, esito, usa
    return tab


def da_controllare(tab: pd.DataFrame) -> bool:
    """Serve il tuo controllo? (differenze, unità da convertire a mano, esami nuovi)"""
    return bool(((tab["Esito"] == "⚠️ diverso") | tab["Fattore"].isna() | (tab["Esito"] == "➕ nuovo esame")).any())


def salva_referto(giorno: str, laboratorio: str, righe: pd.DataFrame, catalogo: pd.DataFrame,
                  pdf: tuple[str, bytes] | None) -> tuple[int, int]:
    """Salva i risultati abbinati. Ritorna (risultati salvati, nuovi esami)."""
    chiave = {f"{r['nome']} | {r['unita']}": r for _, r in catalogo.iterrows()}
    nuovi = salvati = 0
    with db.connessione() as conn:
        pid = _prelievo_id(conn, giorno, laboratorio or None)
        for _, r in righe[righe["Includi"]].iterrows():
            f = r["Fattore"]
            f = 1.0 if f is None or pd.isna(f) else float(f)
            if r["Esame nel riepilogo"] == "➕ Nuovo esame":
                eid = _esame_id(conn, r["Nel referto"].upper(), r["Unità referto"])
                nuovi += 1
            else:
                eid = int(chiave[r["Esame nel riepilogo"]]["id"])
            if r.get("Usa", "Referto") != "Riepilogo":      # per le differenze puoi tenere il valore del riepilogo
                v, testo = converti(r)
                _scrivi(conn, pid, eid, v, testo, 1 if r["fuori"] else 0, r["rif_testo"] or None)
            lo = r["rif_min"] * f if r["rif_min"] is not None and not pd.isna(r["rif_min"]) else None
            hi = r["rif_max"] * f if r["rif_max"] is not None and not pd.isna(r["rif_max"]) else None
            rif = r["rif_testo"] or None
            if f != 1 and (lo is not None or hi is not None):     # riferimento riportato nell'unità del riepilogo
                rif = (f"{formatta(round(lo, 4))} - {formatta(round(hi, 4))}" if lo is not None and hi is not None
                       else f"< {formatta(round(hi, 4))}" if hi is not None else f"> {formatta(round(lo, 4))}")
            if lo is not None or hi is not None or rif:
                conn.execute("UPDATE sal_esami SET rif_min = ?, rif_max = ?, rif_testo = ? WHERE id = ?",
                             (lo, hi, rif, eid))
            conn.execute("INSERT OR REPLACE INTO sal_alias (nome_referto, unita_referto, esame_id, fattore) "
                         "VALUES (?,?,?,?)", (norm_nome(r["Nel referto"]), norm_unita(r["Unità referto"]), eid, f))
            salvati += 1
        if pdf:
            cartella = db.ARCHIVIO_DIR / "salute" / "analisi"
            cartella.mkdir(parents=True, exist_ok=True)
            nome = re.sub(r"[^\w.\- ]", "_", pdf[0]).strip() or "referto.pdf"
            dest = cartella / f"{giorno}_{nome}"
            dest.write_bytes(pdf[1])
            conn.execute("UPDATE sal_prelievi SET nome_file = ?, percorso = ? WHERE id = ?",
                         (pdf[0], db.percorso_relativo(dest), pid))
    return salvati, nuovi


def tabella(esami_df: pd.DataFrame, ris: pd.DataFrame, date_sel: list[str]) -> pd.DataFrame:
    """Matrice esami x date con il testo da mostrare e il flag fuori range."""
    if ris.empty:
        return pd.DataFrame()
    r = ris[ris["data"].isin(date_sel)]
    testo = r.pivot_table(index="esame_id", columns="data", values="testo", aggfunc="first")
    return testo.reindex(index=esami_df["id"].tolist(), columns=date_sel)


def leggi_json_pacchetto(testo: str) -> list[dict]:
    dati = json.loads(testo)
    return dati if isinstance(dati, list) else dati.get("prelievi", [])


def ordina(esami_df: pd.DataFrame) -> pd.DataFrame:
    """Esami raggruppati per gruppo (nell'ordine dei GRUPPI), poi nell'ordine del tuo riepilogo."""
    if esami_df.empty:
        return esami_df
    pos = {g: i for i, g in enumerate(ORDINE_GRUPPI)}
    return esami_df.assign(_g=esami_df["gruppo"].fillna("Altro").map(lambda g: pos.get(g, 99))) \
        .sort_values(["_g", "ordine", "id"]).drop(columns="_g")


def righe_riepilogo(esami_df: pd.DataFrame, ris: pd.DataFrame, date_sel: list[str],
                    con_gruppi: bool = True) -> list[dict]:
    """Righe per tabella, PDF ed Excel: [{tipo, nome, unita, id, valori: {data: (testo, fuori)}}]."""
    righe, gruppo = [], None
    r_sel = ris[ris["data"].isin(date_sel)] if not ris.empty else ris
    per_esame = {k: g for k, g in r_sel.groupby("esame_id")} if not r_sel.empty else {}
    for _, e in ordina(esami_df).iterrows():
        if con_gruppi and e["gruppo"] != gruppo:
            gruppo = e["gruppo"]
            righe.append({"tipo": "gruppo", "nome": gruppo or "Altro"})
        valori = {}
        for _, r in per_esame.get(e["id"], pd.DataFrame()).iterrows():
            v = None if pd.isna(r["valore"]) else float(r["valore"])
            valori[r["data"]] = (r["testo"] or formatta(v), fuori_range(v, e.to_dict(), r["fuori"]))
        righe.append({"tipo": "esame", "id": int(e["id"]), "nome": e["nome"], "unita": e["unita"] or "",
                      "rif": e["rif_testo"] if isinstance(e["rif_testo"], str) else "", "valori": valori})
    return righe


def salva_risultato_manuale(giorno: str, eid: int, testo: str) -> None:
    """Inserimento o correzione a mano di un singolo valore (stringa vuota = cancella)."""
    with db.connessione() as conn:
        pid = _prelievo_id(conn, giorno)
        if not str(testo or "").strip():
            conn.execute("DELETE FROM sal_risultati WHERE prelievo_id = ? AND esame_id = ?", (pid, eid))
            return
        num = _numero(testo)
        _scrivi(conn, pid, eid, num, formatta(num) if num is not None else str(testo).strip())


def importa_analisi_pacchetto(prelievi_json: list[dict], file_zip=None) -> tuple[int, int]:
    """Analisi da un pacchetto preparato (es. dai documenti del Drive): già abbinate al catalogo per nome e unità."""
    n_p = n_r = 0
    with db.connessione() as conn:
        for p in prelievi_json:
            giorno = str(p.get("data"))[:10]
            pid = _prelievo_id(conn, giorno, p.get("laboratorio"))
            n_p += 1
            for r in p.get("risultati", []):
                eid = _esame_id(conn, r["esame"], r.get("unita") or "")
                num = _numero(r.get("valore"))
                _scrivi(conn, pid, eid, num, r.get("testo") or formatta(num), 1 if r.get("fuori") else 0,
                        r.get("rif_testo"))
                n_r += 1
            if p.get("file") and file_zip is not None:
                try:
                    contenuto = file_zip.read(p["file"])
                except KeyError:
                    continue
                cartella = db.ARCHIVIO_DIR / "salute" / "analisi"
                cartella.mkdir(parents=True, exist_ok=True)
                nome = p["file"].rsplit("/", 1)[-1]
                pulito = re.sub(r"[^\w.\- ]", "_", nome)
                dest = cartella / f"{giorno}_{pulito}"
                dest.write_bytes(contenuto)
                conn.execute("UPDATE sal_prelievi SET nome_file = ?, percorso = ? WHERE id = ?",
                             (nome, db.percorso_relativo(dest), pid))
    return n_p, n_r
