"""
Livello 2: guadagno e rendimento di ogni prodotto NELL'ANNO (non dall'acquisto).

Fonti:
- Fineco: «Rendicontazione Unica» (PDF, Consulenza e investimenti → Report e Diagnosi), periodo dal 1° gennaio.
  Fineco calcola già per ogni prodotto investimenti, disinvestimenti, cedole/dividendi, controvalore, P&L e MWRR:
  l'app li legge così come sono (valore a inizio anno = controvalore + disinvestimenti + proventi
  − investimenti − P&L).
- Mediobanca Premier: «Rendiconto titoli» trimestrale (PDF): posizioni a fine trimestre (quote, prezzo,
  controvalore in euro) e movimenti del trimestre (sottoscrizioni e rimborsi con l'importo in euro).
  Valore a inizio anno = rendiconto al 31/12 dell'anno prima; flussi = movimenti dei rendiconti dell'anno;
  valore finale = rendiconto al 31/12 dell'anno, oppure, se non c'è ancora, le posizioni «I miei titoli»
  più recenti. In quel caso i flussi dopo l'ultimo rendiconto sono STIMATI: variazione delle quote × prezzo
  medio, riportati al totale investito sul conto Mediobanca in quei mesi (movimenti dell'app).
  Rendimento % con il metodo di Dietz modificato (come i rendimenti per istituto).
"""
from __future__ import annotations

import re
from datetime import date, datetime

import pandas as pd

import database as db

SCHEMA = """
CREATE TABLE IF NOT EXISTS pat_rend_fineco (
    anno       INTEGER NOT NULL,
    al         TEXT NOT NULL,          -- data di aggiornamento del report
    sezione    TEXT NOT NULL,          -- Dossier principale | Dossier Advice | Assicurazione | Posizioni chiuse
    classe     TEXT,                   -- Fondi e Sicav, Azioni, Obbligazioni, ETF…
    isin       TEXT,
    tipologia  TEXT,                   -- PIC | PAC
    prodotto   TEXT NOT NULL,
    quote      REAL,
    proventi   REAL,
    investito  REAL,
    disinvestito REAL,
    giacenza   REAL,
    valore     REAL,
    guadagno   REAL,
    mwrr       REAL
);
CREATE INDEX IF NOT EXISTS ix_rend_fineco ON pat_rend_fineco (anno);
CREATE TABLE IF NOT EXISTS pat_mb_rendiconti (
    data       TEXT NOT NULL,          -- fine trimestre
    isin       TEXT NOT NULL,
    prodotto   TEXT,
    quantita   REAL,
    valuta     TEXT,
    prezzo     REAL,
    valore     REAL,                   -- controvalore in euro
    PRIMARY KEY (data, isin, prodotto)
);
CREATE TABLE IF NOT EXISTS pat_mb_movimenti (
    data       TEXT NOT NULL,
    operazione TEXT NOT NULL,          -- SOTTOSCRIZIONE | RIMBORSO
    prodotto   TEXT NOT NULL,
    quantita   REAL,
    prezzo     REAL,
    valuta     TEXT,
    importo    REAL NOT NULL,          -- in euro: > 0 investito, < 0 rimborsato
    rendiconto TEXT,                   -- data del rendiconto da cui viene
    UNIQUE (data, operazione, prodotto, quantita, importo)
);
"""

MEDIOBANCA = "Mediobanca Premier"
FINECO = "Fineco"


def init_db(conn) -> None:
    conn.executescript(SCHEMA)


def _n(s: str) -> float:
    return float(s.replace("€", "").replace(".", "").replace(",", ".").strip())


def _testo_pdf(file) -> str:
    import pypdf
    file.seek(0)
    testo = "\n".join(p.extract_text() or "" for p in pypdf.PdfReader(file).pages)
    file.seek(0)
    return testo


def tipo_file(file) -> str | None:
    """'fineco' | 'mediobanca' | None (solo PDF)."""
    if not file.name.lower().endswith(".pdf"):
        return None
    try:
        t = _testo_pdf(file)[:3000]
    except Exception:
        return None
    if "REPORT DI RENDICONTAZIONE" in t or "Rendicontazione" in t and "MWRR" in t:
        return "fineco"
    if "RENDICONTO TITOLI AL" in t:
        return "mediobanca"
    return None


# --------------------------------------------------------------------------
# Fineco · Rendicontazione Unica
# --------------------------------------------------------------------------
_RIGA = re.compile(
    r"(?P<isin>\b[A-Z]{2}[A-Z0-9]{9}\d)\s+(?:(?P<tip>PIC|PAC)\s+)?(?P<quote>[\d.]+,\d+)\s+(?P<carico>[\d.]+,\d+)€\s+"
    r"(?P<div>-?[\d.]+,\d+)€\s+(?P<inv>-?[\d.]+,\d+)€\s+(?P<dis>-?[\d.]+,\d+)€\s+(?P<giac>-?[\d.]+,\d+)€\s+"
    r"(?P<ctrv>-?[\d.]+,\d+)€\s+(?P<pl>-?[\d.]+,\d+)€\s+(?P<mwrr>-?[\d.]+,\d+)%")
_CLASSI = ("Fondi e Sicav", "Azioni", "Obbligazioni", "ETF", "Certificati")


def leggi_fineco(file) -> tuple[int, date, pd.DataFrame]:
    """-> (anno, aggiornato al, righe). Una riga per prodotto, più assicurazioni e posizioni chiuse."""
    testo = _testo_pdf(file)
    m = re.search(r"dal (\d\d/\d\d/(\d{4})) al (\d\d/\d\d/\d{4})", testo)
    if not m:
        raise ValueError("periodo del report non trovato")
    anno = int(m.group(2))
    al = datetime.strptime(m.group(3), "%d/%m/%Y").date()
    if not m.group(1).startswith("01/01"):
        raise ValueError(f"il report parte dal {m.group(1)}: scaricalo dal 1° gennaio")
    righe, sezione, classe, nome = [], "Dossier principale", None, []
    for riga in testo.splitlines():
        r = riga.strip()
        if not r:
            continue
        if r.startswith("Dossier Ordinario"):
            sezione, nome = "Dossier principale", []
            continue
        if r.startswith("Dossier Advice"):
            sezione, nome = "Dossier Advice", []
            continue
        c = next((k for k in _CLASSI if r == k or r.startswith(k + " Peso")), None)
        if c:
            classe, nome = c, []
            continue
        if r.startswith(("Nome ISIN", "FinecoBank", "Gruppo Bancario", "- PEC", "REPORT DI", "Periodo di",
                         "Pagina", "Investimenti", "Disinvestimenti", "Dividendi", "Ctrv", "P&L", "Peso")) \
                or re.fullmatch(r"[-\d.,€%\s]+", r):
            nome = []
            continue
        if r.startswith("Posizioni chiuse"):
            pl = re.search(r"P&L\s+(-?[\d.]+,\d+)€", r)
            if pl:
                righe.append(dict(sezione="Posizioni chiuse", classe=None, isin=None, tipologia=None,
                                  prodotto=f"Prodotti venduti nel {anno}", quote=None, proventi=None,
                                  investito=None, disinvestito=None, giacenza=None, valore=0.0,
                                  guadagno=_n(pl.group(1)), mwrr=None))
            nome = []
            continue
        x = _RIGA.search(r)
        if x and classe:
            prima = r[:x.start()].strip()
            prodotto = " ".join(nome + ([prima] if prima else [])).strip()
            righe.append(dict(sezione=sezione, classe=classe, isin=x["isin"], tipologia=x["tip"],
                              prodotto=prodotto or x["isin"], quote=_n(x["quote"]), proventi=_n(x["div"]),
                              investito=_n(x["inv"]), disinvestito=abs(_n(x["dis"])), giacenza=_n(x["giac"]),
                              valore=_n(x["ctrv"]), guadagno=_n(x["pl"]), mwrr=_n(x["mwrr"]) / 100))
            nome = []
            continue
        if classe and not r.startswith(("Approfondimenti", "Movimenti", "Data valuta")):
            nome.append(r)
        if r.startswith("Approfondimenti"):
            classe = None
    # assicurazioni (P-Plan…): una riga per polizza
    blocco = testo[testo.find("Assicurazione Peso"):] if "Assicurazione Peso" in testo else ""
    inv_ass = re.search(r"Assicurazione\s+Investimenti\s+(-?[\d.]+,\d+)€\s+Disinvestimenti\s+(-?[\d.]+,\d+)€",
                        testo)
    for p in re.finditer(r"Polizza Compagnia Prodotto Decorrenza[^\n]*\n(?P<testa>.*?)\s(?P<dec>\d\d/\d\d/\d{4})\s+"
                         r"(?P<giac>-?[\d.]+,\d+)€\s+(?P<val>-?[\d.]+,\d+)€\s+(?P<pl>-?[\d.]+,\d+)€\s+"
                         r"(?P<mwrr>-?[\d.]+,\d+)%", blocco, re.S):
        testa = " ".join(p["testa"].split())
        nome = re.split(r"\s+(?:UNICREDIT|GENERALI|ALLIANZ|AXA|POSTE|CNP|ZURICH)\b", testa)[0]
        righe.append(dict(sezione="Assicurazione", classe="Polizze", isin=None, tipologia=None,
                          prodotto=nome or "Polizza", quote=None, proventi=0.0,
                          investito=_n(inv_ass.group(1)) if inv_ass else 0.0,
                          disinvestito=abs(_n(inv_ass.group(2))) if inv_ass else 0.0,
                          giacenza=_n(p["giac"]), valore=_n(p["val"]), guadagno=_n(p["pl"]),
                          mwrr=_n(p["mwrr"]) / 100))
    if not righe:
        raise ValueError("nessun prodotto trovato nel report")
    df = pd.DataFrame(righe)
    # posizioni chiuse: il report dà solo il P&L; investimenti, vendite e proventi sono la differenza tra i
    # totali del dossier principale e la somma dei prodotti ancora in portafoglio
    tot = re.search(r"Ordinario n\..*?Investimenti\s+(-?[\d.]+,\d+)€\s+Disinvestimenti\s+(-?[\d.]+,\d+)€\s+"
                    r"Dividendi\s+(-?[\d.]+,\d+)€", testo, re.S)
    chiuse = df["sezione"] == "Posizioni chiuse"
    if tot is not None and chiuse.any():
        princ = df[df["sezione"] == "Dossier principale"]
        df.loc[chiuse, "investito"] = max(0.0, _n(tot.group(1)) - princ["investito"].sum())
        df.loc[chiuse, "disinvestito"] = max(0.0, abs(_n(tot.group(2))) - princ["disinvestito"].sum())
        df.loc[chiuse, "proventi"] = max(0.0, _n(tot.group(3)) - princ["proventi"].sum())
    return anno, al, df


def salva_fineco(anno: int, al: date, df: pd.DataFrame, giacenza: float | None = None) -> None:
    with db.connessione() as conn:
        if giacenza:
            conn.execute("INSERT OR REPLACE INTO app_meta (chiave, valore) VALUES (?, ?)",
                         (f"rend_fineco_giacenza_{anno}", str(giacenza)))
        conn.execute("DELETE FROM pat_rend_fineco WHERE anno=?", (anno,))
        conn.executemany(
            """INSERT INTO pat_rend_fineco (anno, al, sezione, classe, isin, tipologia, prodotto, quote, proventi,
                   investito, disinvestito, giacenza, valore, guadagno, mwrr) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
            [(anno, al.isoformat(), r.sezione, r.classe, r.isin, r.tipologia, r.prodotto, r.quote, r.proventi,
              r.investito, r.disinvestito, r.giacenza, r.valore, r.guadagno, r.mwrr) for r in df.itertuples()])


def totali_fineco(file) -> dict:
    """Totali dichiarati nel report, per il controllo."""
    t = _testo_pdf(file)
    out = {}
    m = re.search(r"Totale Patrimonio\s+([\d.]+,\d+)€\s+Giac\. media\s+([\d.]+,\d+)€\s+MWRR\s+([+-]?[\d.]+,\d+)%\s+"
                  r"P&L\s+([+-]?[\d.]+,\d+)€", t, re.S)
    if m:
        out = {"patrimonio": _n(m.group(1)), "giacenza": _n(m.group(2)), "mwrr": _n(m.group(3)) / 100,
               "guadagno": _n(m.group(4))}
    return out


# --------------------------------------------------------------------------
# Mediobanca · Rendiconto titoli trimestrale
# --------------------------------------------------------------------------
_POS = re.compile(r"(?P<isin>\b[A-Z]{2}[A-Z0-9]{9}\d)\s+(?P<nome>.*?)\s+FANZOLA\s+MARCO\s+(?P<val>EUR|USD|CHF|GBP|JPY)\s+"
                  r"(?P<q>[\d.]+(?:,\d+)?)\s+(?P<p>[\d.]+(?:,\d+)?)\s*(?:\[\d\s*\]?\s*\]?)?\s*(?P<c>[\d.]+,\d+)", re.S)
_MOV = re.compile(r"(?P<d>\d\d/\d\d/\d{4})\s+(?P<op>SOTTOSCRIZION[EI]|RIMBORSO)\s+(?:CERTIFICATES\s+)?(?P<nome>.+?)\s+"
                  r"(?P<q>[\d.]+(?:,\d+)?)\s+(?P<p>[\d.]+(?:,\d+)?)\s*(?P<val>EUR|USD|CHF|GBP|JPY)\s+(?:-|[\d.,]+)\s+"
                  r"(?P<imp>[+-][\d.]+,\d+)")


def norm(nome: str) -> str:
    return re.sub(r"[^A-Z0-9]", "", str(nome or "").upper())


def leggi_mediobanca(file) -> tuple[date, pd.DataFrame, pd.DataFrame]:
    """-> (data del rendiconto, posizioni, movimenti del trimestre)."""
    testo = _testo_pdf(file)
    m = re.search(r"RENDICONTO TITOLI AL (\d\d/\d\d/\d{4})", testo)
    if not m:
        raise ValueError("non è un rendiconto titoli Mediobanca")
    al = datetime.strptime(m.group(1), "%d/%m/%Y").date()
    # le pagine ripetono intestazioni e indirizzo: le tolgo prima di cercare le posizioni
    pulito = re.sub(r"INTESTAZIONE:.*?\d+/\d+ pagine", " ", testo, flags=re.S)
    pulito = re.sub(r"\d\d/\d\d\s*\d\d/\d\d", " ", pulito)
    parte_pos = pulito.split("CEDOLE INCASSATE")[0]
    pos = []
    for p in _POS.finditer(parte_pos):
        nome = " ".join(p["nome"].split())
        if "COVERED WARRANT" in nome:
            continue
        pos.append(dict(isin=p["isin"], prodotto=nome, quantita=_n(p["q"]), valuta=p["val"],
                        prezzo=_n(p["p"]), valore=_n(p["c"])))
    pos = pd.DataFrame(pos).drop_duplicates() if pos else pd.DataFrame()
    if not pos.empty:   # stesso titolo su più righe (es. una sottoscrizione in corso): le sommo
        pos = pos.groupby("isin", as_index=False).agg(prodotto=("prodotto", "first"), quantita=("quantita", "sum"),
                                                     valuta=("valuta", "first"), prezzo=("prezzo", "first"),
                                                     valore=("valore", "sum"))
    tot = re.search(r"CONTROVALORE TITOLI\s+([\d.]+,\d+)", testo)
    if tot and not pos.empty and abs(pos["valore"].sum() - _n(tot.group(1))) > 1:
        raise ValueError(f"posizioni lette {pos['valore'].sum():,.2f} € ≠ controvalore del rendiconto "
                         f"{_n(tot.group(1)):,.2f} €")
    movimenti = " ".join(testo.split("CEDOLE INCASSATE")[-1].split())
    mov = [dict(data=datetime.strptime(x["d"], "%d/%m/%Y").date(), operazione="RIMBORSO" if x["op"] == "RIMBORSO"
                else "SOTTOSCRIZIONE", prodotto=" ".join(x["nome"].split()), quantita=_n(x["q"]),
                prezzo=_n(x["p"]), valuta=x["val"], importo=-_n(x["imp"])) for x in _MOV.finditer(movimenti)]
    mov = pd.DataFrame(mov)
    # controllo con i totali del trimestre in fondo all'elenco
    t = re.search(r"(-[\d.]+,\d+)\s+\+([\d.]+,\d+)\s+Cordiali", movimenti)
    if t and not mov.empty:
        inv, dis = _n(t.group(1).lstrip("-")), _n(t.group(2))
        if abs(mov.loc[mov.importo > 0, "importo"].sum() - inv) > 1 or abs(-mov.loc[mov.importo < 0, "importo"].sum() - dis) > 1:
            raise ValueError("movimenti letti diversi dai totali del rendiconto")
    return al, pos, mov


def salva_mediobanca(al: date, pos: pd.DataFrame, mov: pd.DataFrame) -> None:
    with db.connessione() as conn:
        conn.execute("DELETE FROM pat_mb_rendiconti WHERE data=?", (al.isoformat(),))
        conn.executemany("INSERT OR REPLACE INTO pat_mb_rendiconti VALUES (?,?,?,?,?,?,?)",
                         [(al.isoformat(), r.isin, r.prodotto, r.quantita, r.valuta, r.prezzo, r.valore)
                          for r in pos.itertuples()])
        conn.execute("DELETE FROM pat_mb_movimenti WHERE rendiconto=?", (al.isoformat(),))
        conn.executemany("""INSERT OR IGNORE INTO pat_mb_movimenti (data, operazione, prodotto, quantita, prezzo,
                                valuta, importo, rendiconto) VALUES (?,?,?,?,?,?,?,?)""",
                         [(r.data.isoformat(), r.operazione, r.prodotto, r.quantita, r.prezzo, r.valuta, r.importo,
                           al.isoformat()) for r in mov.itertuples()])


# --------------------------------------------------------------------------
# Calcolo
# --------------------------------------------------------------------------
def _capitale_medio(v0: float, flussi: list[tuple[date, float]], inizio: date, fine: date) -> float:
    """Dietz modificato: capitale iniziale + ogni flusso pesato per la parte d'anno in cui è stato investito."""
    giorni = max(1, (fine - inizio).days)
    return v0 + sum(x * max(0, (fine - d).days) / giorni for d, x in flussi)


def anni_disponibili() -> list[int]:
    anni = {r["anno"] for r in db.leggi("SELECT DISTINCT anno FROM pat_rend_fineco")}
    date_mb = [pd.to_datetime(r["data"]).date() for r in db.leggi("SELECT DISTINCT data FROM pat_mb_rendiconti")]
    anni |= {d.year + 1 for d in date_mb if d.month == 12 and d.day == 31}
    return sorted(anni, reverse=True)


def calcola_fineco(anno: int) -> pd.DataFrame:
    righe = db.leggi("SELECT * FROM pat_rend_fineco WHERE anno=?", (anno,))
    if not righe:
        return pd.DataFrame()
    df = pd.DataFrame(righe)
    for c in ("proventi", "investito", "disinvestito", "valore", "guadagno"):
        df[c] = df[c].fillna(0.0)
    df["inizio"] = df["valore"] + df["disinvestito"] + df["proventi"] - df["investito"] - df["guadagno"]
    df.loc[df["sezione"] == "Posizioni chiuse", "inizio"] = None
    df["istituto"] = FINECO
    df["rendimento"] = df["mwrr"]
    df["capitale"] = df["giacenza"].fillna(0.0)
    # la giacenza media totale del report non è la somma di quelle dei prodotti: la differenza va sulla riga
    # delle posizioni chiuse, così il rendimento complessivo coincide con il MWRR di Fineco
    tot = db.leggi_valore("SELECT valore FROM app_meta WHERE chiave=?", (f"rend_fineco_giacenza_{anno}",))
    chiuse = df["sezione"] == "Posizioni chiuse"
    if tot and chiuse.any():
        df.loc[chiuse, "capitale"] = float(tot) - df.loc[~chiuse, "capitale"].sum()
    df["stima"] = False
    df["al"] = pd.to_datetime(df["al"]).dt.date
    df["dettaglio"] = df["sezione"] + df["tipologia"].map(lambda t: f" · {t}" if isinstance(t, str) and t else "")
    return df[["istituto", "dettaglio", "classe", "isin", "prodotto", "inizio", "investito", "disinvestito",
               "proventi", "valore", "guadagno", "rendimento", "capitale", "al", "stima"]]


def _q4_app(dopo: date, fino: date) -> tuple[float, float]:
    """Investito e disinvestito sul conto Mediobanca (movimenti dell'app) tra due date."""
    r = db.leggi("""SELECT c.nome AS cat, SUM(m.importo) AS tot FROM pat_movimenti m
                    JOIN pat_metodi me ON me.id=m.metodo_id JOIN pat_categorie c ON c.id=m.categoria_id
                    WHERE me.nome='Conto Mediobanca' AND m.data > ? AND m.data <= ?
                      AND c.nome IN ('Investimenti', 'Disinvestimenti') GROUP BY c.nome""",
                 (dopo.isoformat(), fino.isoformat()))
    d = {x["cat"]: abs(x["tot"] or 0) for x in r}
    return d.get("Investimenti", 0.0), d.get("Disinvestimenti", 0.0)


def calcola_mediobanca(anno: int, finali: pd.DataFrame | None = None) -> tuple[pd.DataFrame, str]:
    """finali: posizioni «I miei titoli» (isin, prodotto, quantita, valore_mercato, data) se manca il rendiconto
    al 31/12 dell'anno. -> (righe, nota)."""
    inizio, fine_anno = date(anno - 1, 12, 31), date(anno, 12, 31)
    rend = pd.DataFrame(db.leggi("SELECT * FROM pat_mb_rendiconti"))
    if rend.empty or inizio.isoformat() not in set(rend["data"]):
        return pd.DataFrame(), f"Manca il rendiconto titoli Mediobanca al 31/12/{anno - 1}."
    rend["data"] = pd.to_datetime(rend["data"]).dt.date
    date_r = sorted(d for d in rend["data"].unique() if inizio <= d <= fine_anno)
    ultimo = date_r[-1]
    mov = pd.DataFrame(db.leggi("SELECT * FROM pat_mb_movimenti WHERE data > ? AND data <= ?",
                                (inizio.isoformat(), ultimo.isoformat())))
    if not mov.empty:
        mov["data"] = pd.to_datetime(mov["data"]).dt.date
    v0 = rend[rend["data"] == inizio]
    # nome (come scritto nei movimenti) -> ISIN, usando tutte le posizioni dei rendiconti
    nomi: dict[str, set] = {}
    for r in rend.itertuples():
        nomi.setdefault(norm(r.prodotto), set()).add(r.isin)
    quant = {(r.data, r.isin): r.quantita for r in rend.itertuples()}

    def isin_di(m) -> str | None:
        cand = nomi.get(norm(m.prodotto), set())
        if len(cand) == 1:
            return next(iter(cand))
        # stesso nome per più ISIN (es. due certificati BSKT/MEDI 31): quello le cui quote cambiano di tanto
        prima = max([d for d in date_r + [inizio] if d < m.data], default=inizio)
        dopo = min([d for d in date_r if d >= m.data], default=None)
        segno = 1 if m.importo > 0 else -1
        for i in cand:
            if dopo and abs((quant.get((dopo, i), 0) - quant.get((prima, i), 0)) - segno * m.quantita) < 0.01:
                return i
        return next(iter(cand)) if cand else None

    flussi: dict[str, list] = {}
    for m in mov.itertuples() if not mov.empty else []:
        i = isin_di(m) or f"?{norm(m.prodotto)}"
        flussi.setdefault(i, []).append((m.data, float(m.importo)))

    nome_di = {r.isin: r.prodotto for r in rend.sort_values("data").itertuples()}
    if ultimo == fine_anno:
        fin = rend[rend["data"] == fine_anno][["isin", "quantita", "valore"]]
        al, stima, nota = fine_anno, False, f"Dati esatti dai rendiconti Mediobanca fino al 31/12/{anno}."
    else:
        if finali is None or finali.empty:
            return pd.DataFrame(), "Mancano le posizioni attuali Mediobanca («I miei titoli»)."
        al = pd.to_datetime(finali["data"]).max().date()
        fin = finali.rename(columns={"valore_mercato": "valore"})[["isin", "quantita", "valore", "prodotto"]]
        for r in fin.itertuples():
            nome_di.setdefault(r.isin, r.prodotto)
        fin = fin[["isin", "quantita", "valore"]]
        stima = True
        # flussi dopo l'ultimo rendiconto: variazione delle quote × prezzo medio, riportati al totale del conto
        base = rend[rend["data"] == ultimo].set_index("isin")
        ora = fin.set_index("isin")
        inv_app, dis_app = _q4_app(ultimo, al)
        stime, spariti, nuovi = {}, [], []
        for i in set(base.index) | set(ora.index):
            if i in base.index and i in ora.index:
                dq = ora.at[i, "quantita"] - base.at[i, "quantita"]
                if abs(dq) > 1e-6:
                    p = (base.at[i, "valore"] / base.at[i, "quantita"] + ora.at[i, "valore"] / ora.at[i, "quantita"]) / 2
                    stime[i] = dq * p
            elif i in base.index:
                spariti.append(i)
            else:
                nuovi.append(i)
        conversione = {}
        if len(spariti) == 1 and len(nuovi) == 1 and dis_app < 0.5 * base.at[spariti[0], "valore"]:
            conversione[spariti[0]] = nuovi[0]   # stesso fondo con nuovo codice (fusione o cambio di classe)
        else:
            for i in spariti:
                stime[i] = -base.at[i, "valore"]
            for i in nuovi:
                stime[i] = ora.at[i, "valore"]
        pos_tot = sum(x for x in stime.values() if x > 0)
        resto = inv_app - pos_tot
        if conversione and resto > 0:
            stime[next(iter(conversione.values()))] = resto
        elif pos_tot > 0 and inv_app > 0:
            stime = {i: (x * inv_app / pos_tot if x > 0 else x) for i, x in stime.items()}
        meta = ultimo + (al - ultimo) / 2
        for i, x in stime.items():
            flussi.setdefault(i, []).append((meta, float(x)))
        for vecchio, nuovo in conversione.items():
            flussi.setdefault(nuovo, []).extend(flussi.pop(vecchio, []))
            v0 = v0.assign(isin=v0["isin"].replace(vecchio, nuovo))
        nota = (f"Rendiconti Mediobanca fino al {ultimo:%d/%m/%Y}; dopo, flussi stimati dalla variazione delle quote "
                f"(investiti sul conto in quei mesi: {_euro(inv_app)}). Diventano esatti caricando il rendiconto al "
                f"31/12/{anno}.")
    inizio_v = v0.groupby("isin")["valore"].sum()
    fine_v = fin.groupby("isin")["valore"].sum()
    righe = []
    for i in sorted(set(inizio_v.index) | set(fine_v.index) | set(flussi)):
        f = flussi.get(i, [])
        a, b = float(inizio_v.get(i, 0.0)), float(fine_v.get(i, 0.0))
        inv = sum(x for _, x in f if x > 0)
        dis = -sum(x for _, x in f if x < 0)
        g = b - a - inv + dis
        cap = _capitale_medio(a, f, inizio, al)
        righe.append(dict(istituto=MEDIOBANCA, dettaglio="Dossier titoli" if b > 0 else f"Venduti nel {anno}",
                          classe="Certificati" if str(nome_di.get(i, "")).startswith(("BSKT", "SX7E", "HSCEI"))
                          else "Fondi e Sicav", isin=None if i.startswith("?") else i,
                          prodotto=nome_di.get(i, i.lstrip("?")), inizio=a, investito=inv, disinvestito=dis,
                          proventi=0.0, valore=b, guadagno=g, rendimento=g / cap if cap > 1 else None, capitale=cap,
                          al=al, stima=stima and any(d > ultimo for d, _ in f)))
    return pd.DataFrame(righe), nota


def rendimenti(anno: int, finali_mb: pd.DataFrame | None = None) -> tuple[pd.DataFrame, list[str]]:
    note = []
    parti = []
    fin = calcola_fineco(anno)
    if fin.empty:
        note.append(f"Manca la Rendicontazione Unica Fineco del {anno}.")
    else:
        parti.append(fin)
        note.append(f"Fineco: dati della Rendicontazione Unica aggiornati al {fin['al'].max():%d/%m/%Y} "
                    "(P&L e MWRR calcolati da Fineco).")
    mb, nota = calcola_mediobanca(anno, finali_mb)
    note.append(f"Mediobanca: {nota}")
    if not mb.empty:
        parti.append(mb)
    return (pd.concat(parti, ignore_index=True) if parti else pd.DataFrame()), note


# --------------------------------------------------------------------------
# Interfaccia
# --------------------------------------------------------------------------
def _euro(x) -> str:
    if x is None or pd.isna(x):
        return ""
    return f"€ {x:,.0f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _perc(x) -> str | None:
    return None if x is None or pd.isna(x) else f"{x:+.1%}".replace(".", ",")


def carica() -> None:
    """Caricamento dei report: Rendicontazione Unica Fineco e rendiconti titoli Mediobanca (anche tutti insieme)."""
    import streamlit as st
    v = st.session_state.setdefault("prend_v", 0)
    files = st.file_uploader("Report PDF: Rendicontazione Unica Fineco e/o rendiconti titoli Mediobanca",
                             type=["pdf"], accept_multiple_files=True, key=f"prend_f_{v}")
    if not files:
        return
    letti, errori = [], []
    for f in files:
        try:
            t = tipo_file(f)
            if t == "fineco":
                anno, al, df = leggi_fineco(f)
                tot = totali_fineco(f)
                ok = not tot or abs(df["guadagno"].sum() - tot["guadagno"]) < 2
                letti.append(("fineco", (anno, al, df, tot.get("giacenza")),
                              f"**Fineco** · Rendicontazione Unica {anno} al {al:%d/%m/%Y}: {len(df)} righe, "
                              f"guadagno {_euro(df['guadagno'].sum())}" + ("" if ok else
                              f" ⚠️ diverso dal totale del report ({_euro(tot['guadagno'])})")))
            elif t == "mediobanca":
                al, pos, mov = leggi_mediobanca(f)
                letti.append(("mediobanca", (al, pos, mov),
                              f"**Mediobanca** · rendiconto al {al:%d/%m/%Y}: {len(pos)} titoli "
                              f"({_euro(pos['valore'].sum())}), {len(mov)} movimenti nel trimestre"))
            else:
                errori.append(f"{f.name}: non riconosciuto (servono la Rendicontazione Unica Fineco o il "
                              "rendiconto titoli Mediobanca)")
        except Exception as e:
            errori.append(f"{f.name}: {e}")
    for e in errori:
        st.error(e)
    if not letti:
        return
    st.success("  \n".join(m for *_, m in letti))
    if st.button("💾 Salva i report", type="primary", key=f"prend_ok_{v}"):
        for tipo, dati, _ in letti:
            if tipo == "fineco":
                salva_fineco(*dati)
            else:
                salva_mediobanca(*dati)
        st.session_state["prend_v"] = v + 1
        st.rerun()


def sezione(finali_mb: pd.DataFrame | None = None) -> None:
    """Guadagno e rendimento di ogni prodotto nell'anno."""
    import altair as alt
    import streamlit as st
    anni = anni_disponibili()
    with st.expander("📥 Carica i report di rendimento" + ("" if anni else " (per iniziare)"), expanded=not anni):
        st.caption("**Fineco**: Rendicontazione Unica in PDF, periodo dal 1° gennaio (Consulenza e investimenti → "
                   "Report e Diagnosi). **Mediobanca Premier**: rendiconti titoli trimestrali in PDF, compreso "
                   "quello al 31/12 dell'anno prima. Puoi caricarli tutti insieme; ricaricarli aggiorna i dati.")
        carica()
    if not anni:
        return
    anno = anni[0] if len(anni) == 1 else st.segmented_control("Anno", anni, default=anni[0], key="prend_anno")
    anno = anno or anni[0]
    df, note = rendimenti(anno, finali_mb)
    if df.empty:
        for n in note:
            st.info(n)
        return
    ist = sorted(df["istituto"].unique())
    scelti = st.pills("Istituto", ist, selection_mode="multi", default=ist, key="prend_ist") or ist
    x = df[df["istituto"].isin(scelti)].copy()
    inizio, inv, dis = x["inizio"].sum(), x["investito"].sum(), x["disinvestito"].sum()
    g, cap = x["guadagno"].sum(), x["capitale"].sum()
    k = st.columns(4)
    k[0].metric(f"📅 Valore al 31/12/{anno - 1}", _euro(inizio))
    k[1].metric("➕ Versato nell'anno (netto)", _euro(inv - dis),
                help=f"Investito {_euro(inv)} − venduto/rimborsato {_euro(dis)}")
    k[2].metric(f"🌱 Guadagno {anno}", _euro(g), _perc(g / cap) if cap > 1 else None,
                help="Comprende cedole e dividendi. La % è sul capitale medio investito nell'anno (tiene conto di "
                     "quando sono entrati e usciti i soldi), come il MWRR di Fineco.")
    k[3].metric("📊 Valore oggi", _euro(x["valore"].sum()))

    # riepilogo per istituto
    r = x.groupby("istituto").agg(inizio=("inizio", "sum"), investito=("investito", "sum"),
                                  disinvestito=("disinvestito", "sum"), proventi=("proventi", "sum"),
                                  valore=("valore", "sum"), guadagno=("guadagno", "sum"), capitale=("capitale", "sum"),
                                  al=("al", "max"))
    r["rend"] = r["guadagno"] / r["capitale"].where(r["capitale"] > 1)
    r = r.reset_index()
    r = pd.concat([r, pd.DataFrame([{"istituto": "TOTALE", "inizio": inizio, "investito": inv, "disinvestito": dis,
                                     "proventi": x["proventi"].sum(), "valore": x["valore"].sum(), "guadagno": g,
                                     "rend": g / cap if cap > 1 else None, "al": None}])], ignore_index=True)
    vista = r[["istituto", "inizio", "investito", "disinvestito", "proventi", "valore", "guadagno", "rend", "al"]]
    vista.columns = ["Istituto", f"Valore 31/12/{anno - 1}", "Investito", "Venduto / rimborsato",
                     "Cedole e dividendi", "Valore oggi", "Guadagno", "Rendimento", "Dati al"]
    euro = st.column_config.NumberColumn(format="euro")
    st.dataframe(vista, hide_index=True, width="stretch",
                 column_config={c: euro for c in vista.columns[1:7]} |
                 {"Rendimento": st.column_config.NumberColumn(format="percent"),
                  "Dati al": st.column_config.DateColumn(format="DD/MM/YYYY")})

    # dettaglio prodotti
    st.markdown(f"###### Ogni prodotto nel {anno}")
    p = x.sort_values("guadagno", ascending=False)
    p["prodotto"] = [("≈ " if s else "") + str(n) for n, s in zip(p["prodotto"], p["stima"])]
    vista = p[["istituto", "prodotto", "isin", "dettaglio", "inizio", "investito", "disinvestito", "proventi",
               "valore", "guadagno", "rendimento"]]
    vista.columns = ["Istituto", "Prodotto", "ISIN", "Dove", f"31/12/{anno - 1}", "Investito", "Venduto",
                     "Cedole/div.", "Oggi", "Guadagno", "Rendimento"]
    st.dataframe(vista, hide_index=True, width="stretch", height=min(38 * (len(vista) + 1) + 3, 600),
                 column_config={c: euro for c in vista.columns[4:10]} |
                 {"Rendimento": st.column_config.NumberColumn(format="percent")})
    for n in note:
        st.caption("ℹ️ " + n)
    if p["stima"].any():
        st.caption("≈ = flussi degli ultimi mesi stimati (vedi sopra).")
    st.caption("Rendimento = guadagno dell'anno diviso il capitale medio investito (MWRR): un prodotto comprato "
               "a novembre conta solo per i mesi in cui c'era. Per i prodotti venduti nell'anno il valore oggi è 0 e "
               "il guadagno è quello realizzato.")

    if len(p) > 4:
        top = pd.concat([p.nlargest(10, "guadagno"), p.nsmallest(10, "guadagno")]).drop_duplicates(
            subset=["istituto", "prodotto", "dettaglio"])
        top["nome"] = [str(n)[:32] + (f" · {d.split(' · ')[-1]}" if " · " in str(d) else "")
                       for n, d in zip(top["prodotto"], top["dettaglio"])]
        top["nome"] = [n + ("" if i == 0 else " " * i) for n, i in
                       zip(top["nome"], top.groupby("nome").cumcount())]
        top["segno"] = top["guadagno"].map(lambda v: "positivo" if v >= 0 else "negativo")
        graf = alt.Chart(top).mark_bar().encode(
            y=alt.Y("nome:N", sort="-x", title=None, axis=alt.Axis(labelLimit=260)),
            x=alt.X("guadagno:Q", title=f"Guadagno nel {anno} (€)"),
            color=alt.Color("segno:N", legend=None,
                            scale=alt.Scale(domain=["positivo", "negativo"], range=["#2e7d32", "#7B1E3A"])),
            tooltip=[alt.Tooltip("prodotto:N", title="Prodotto"), alt.Tooltip("istituto:N", title="Istituto"),
                     alt.Tooltip("guadagno:Q", title="€", format=",.0f"),
                     alt.Tooltip("rendimento:Q", title="%", format="+.1%")])
        st.markdown(f"###### I 10 prodotti che hanno guadagnato di più e i 10 che hanno perso di più nel {anno}")
        st.altair_chart(graf.properties(height=22 * len(top) + 20), width="stretch")
