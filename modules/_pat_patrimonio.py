"""Patrimonio per istituto: valori per tipo (liquidità, fondi, azioni…) aggiornati a una data.

Ogni aggiornamento di un istituto è una "fotografia" (stessa data, più voci). Il patrimonio
totale somma, per ogni istituto, la fotografia più recente.
"""
from __future__ import annotations

import json
import re
import urllib.request
import xml.etree.ElementTree as ET
from datetime import date, datetime, timedelta

import altair as alt
import pandas as pd
import streamlit as st

import database as db

VALUTE = ["EUR", "HUF", "USD", "CHF", "GBP"]
VOCI = ["Liquidità", "Azioni ed ETF", "Obbligazioni", "Fondi e Sicav", "Polizze",
        "Fondo pensione / TFR", "Altro"]
COLORI = ["#4f7cac", "#1b2440", "#7a9e7e", "#c9a227", "#7B1E3A", "#8d6e63", "#9e9e9e"]

SCHEMA = """
CREATE TABLE IF NOT EXISTS pat_istituti (
    id      INTEGER PRIMARY KEY AUTOINCREMENT,
    nome    TEXT NOT NULL UNIQUE,
    tipo    TEXT,
    attivo  INTEGER DEFAULT 1,
    ordine  INTEGER DEFAULT 0
);
CREATE TABLE IF NOT EXISTS pat_valori (
    id           INTEGER PRIMARY KEY AUTOINCREMENT,
    istituto_id  INTEGER NOT NULL REFERENCES pat_istituti(id),
    data         TEXT NOT NULL,
    voce         TEXT NOT NULL,
    dettaglio    TEXT,
    valore       REAL NOT NULL,
    origine      TEXT DEFAULT 'manuale',
    creato       TEXT DEFAULT (datetime('now','localtime'))
);
CREATE INDEX IF NOT EXISTS idx_pat_valori ON pat_valori(istituto_id, data);
CREATE TABLE IF NOT EXISTS pat_fine_anno (      -- anni passati dal tuo Excel (anche banche chiuse)
    anno      INTEGER NOT NULL,
    data      TEXT NOT NULL,
    istituto  TEXT NOT NULL,
    voce      TEXT NOT NULL,
    valore    REAL NOT NULL
);
"""


def init_db(conn):
    conn.executescript(SCHEMA)
    colonne = {r[1] for r in conn.execute("PRAGMA table_info(pat_valori)")}
    for nome, tipo in (("valuta", "TEXT DEFAULT 'EUR'"), ("importo_valuta", "REAL"), ("cambio", "REAL"),
                       ("quote", "REAL"), ("prezzo", "REAL"), ("valuta_prezzo", "TEXT"), ("controvalore", "REAL"),
                       ("riscatto", "REAL")):
        if nome not in colonne:
            conn.execute(f"ALTER TABLE pat_valori ADD COLUMN {nome} {tipo}")
    # P-Plan Fineco: dalle Polizze al Fondo pensione (anche negli aggiornamenti già salvati)
    conn.execute("""UPDATE pat_valori SET voce='Fondo pensione / TFR', dettaglio=?
                    WHERE voce='Polizze' AND dettaglio='Polizze assicurative'
                      AND istituto_id IN (SELECT id FROM pat_istituti WHERE nome='Fineco')""", (P_PLAN,))


# --------------------------------------------------------------------------
# Cambi (Banca Centrale Europea, aggiornati una volta al giorno)
# --------------------------------------------------------------------------
_URL_BCE = "https://www.ecb.europa.eu/stats/eurofxref/eurofxref-daily.xml"


def _file_cambi():
    cartella = db.DATA_DIR / ".impostazioni"
    cartella.mkdir(parents=True, exist_ok=True)
    return cartella / "cambi.json"


def cambi_bce() -> dict:
    """{'data': 'AAAA-MM-GG', 'cambi': {'HUF': 385.2, ...}} = quante unità di valuta per 1 euro."""
    f = _file_cambi()
    salvati = {}
    try:
        salvati = json.loads(f.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        pass
    if salvati.get("scaricato_il") == date.today().isoformat():
        return salvati
    try:
        with urllib.request.urlopen(_URL_BCE, timeout=8) as r:
            radice = ET.fromstring(r.read())
        cambi, giorno = {}, None
        for el in radice.iter():
            if el.get("time"):
                giorno = el.get("time")
            if el.get("currency") and el.get("rate"):
                cambi[el.get("currency")] = float(el.get("rate"))
        if cambi:
            salvati = {"data": giorno, "cambi": cambi, "scaricato_il": date.today().isoformat()}
            f.write_text(json.dumps(salvati), encoding="utf-8")
    except Exception:
        pass
    return salvati


_URL_BCE_STORICO = "https://www.ecb.europa.eu/stats/eurofxref/eurofxref-hist.zip"
_STORICO_CACHE: dict = {}


def _cambi_storici() -> pd.DataFrame:
    """Cambi BCE giornalieri dal 1999 (file ufficiale), scaricati al massimo una volta al giorno."""
    if "df" in _STORICO_CACHE and _STORICO_CACHE.get("giorno") == date.today():
        return _STORICO_CACHE["df"]
    f = _file_cambi().with_name("cambi_storici.csv")
    vecchio = not f.exists() or datetime.fromtimestamp(f.stat().st_mtime).date() < date.today()
    if vecchio:
        try:
            import io
            import zipfile
            with urllib.request.urlopen(_URL_BCE_STORICO, timeout=15) as r:
                z = zipfile.ZipFile(io.BytesIO(r.read()))
            f.write_bytes(z.read(z.namelist()[0]))
        except Exception:
            pass
    try:
        df = pd.read_csv(f)
        df["Date"] = pd.to_datetime(df["Date"]).dt.date
        df = df.set_index("Date").sort_index()
    except Exception:
        df = pd.DataFrame()
    _STORICO_CACHE.update(df=df, giorno=date.today())
    return df


def tasso_del_giorno(valuta: str, giorno: date) -> float | None:
    """Cambio BCE (unità di valuta per 1 €) del giorno indicato o dell'ultimo giorno lavorativo prima;
    se lo storico non è disponibile usa il cambio di oggi."""
    if valuta == "EUR":
        return 1.0
    df = _cambi_storici()
    if not df.empty and valuta in df.columns:
        serie = df[valuta].dropna()
        serie = serie[serie.index <= giorno]
        if len(serie):
            return float(serie.iloc[-1])
    return tasso(valuta)[0]


def tasso(valuta: str) -> tuple[float | None, str | None]:
    if valuta == "EUR":
        return 1.0, None
    c = cambi_bce()
    return c.get("cambi", {}).get(valuta), c.get("data")


def _euro(x) -> str:
    if x is None or pd.isna(x):
        return ""
    return f"€ {x:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _euro0(x) -> str:
    if x is None or pd.isna(x):
        return ""
    return f"€ {x:,.0f}".replace(",", ".")


# --------------------------------------------------------------------------
# Lettura dei file delle banche
# --------------------------------------------------------------------------
# La riga "Polizze" del Patrimonio totale Fineco è il P-Plan: un piano pensionistico individuale (PIP, art. 9-ter
# D.Lgs. 124/93) di Cisalpina Previdenza, quindi va tra i fondi pensione e non tra le polizze di risparmio.
P_PLAN = "P-Plan 6065 · Cisalpina Previdenza (PIP) · Profilo Attivo"

_FINECO_VOCI = {"azioni, etf e certificati": "Azioni ed ETF", "obbligazioni": "Obbligazioni",
                "fondi e sicav": "Fondi e Sicav"}


def leggi_fineco(file, nome_file: str = "") -> dict:
    """File 'Patrimonio totale' esportato da Fineco (.xls). Ritorna {data, voci, totale_banca}."""
    grezzo = pd.read_excel(file, header=None, sheet_name=0)
    righe = []
    for _, r in grezzo.iterrows():
        etichetta = next((str(v).strip() for v in r if isinstance(v, str) and v.strip()), None)
        valore = next((float(v) for v in reversed(list(r)) if isinstance(v, (int, float)) and not pd.isna(v)), None)
        if etichetta:
            righe.append((etichetta, valore))
    if not any(e.lower() == "patrimonio totale" for e, _ in righe):
        raise ValueError("Non sembra il file 'Patrimonio totale' di Fineco.")
    voci, dossier, totale = [], None, None
    for etichetta, valore in righe:
        e = etichetta.lower()
        if e == "patrimonio totale":
            totale = valore
        elif e == "totale liquidità":
            voci.append(("Liquidità", "Conto corrente (saldo disponibile)", valore or 0))
        elif e.startswith("dossier"):
            dossier = etichetta
        elif e in _FINECO_VOCI and dossier:
            voci.append((_FINECO_VOCI[e], dossier, valore or 0))
        elif e.startswith("polizze"):
            voci.append(("Fondo pensione / TFR", P_PLAN, valore or 0))
        elif e.startswith("totale operazioni in corso") and valore:
            voci.append(("Altro", "Operazioni in corso", valore))
    m = re.search(r"(20\d{2})(\d{2})(\d{2})", nome_file or "")
    data = date(int(m[1]), int(m[2]), int(m[3])) if m else date.today()
    return {"data": data, "voci": voci, "totale_banca": totale}


def _numero_it(x) -> float:
    """'1.645,82' -> 1645.82"""
    if x is None or (isinstance(x, float) and pd.isna(x)):
        return 0.0
    if isinstance(x, (int, float)):
        return float(x)
    return float(str(x).strip().replace(".", "").replace(",", ".") or 0)


def leggi_mediobanca_titoli(file, nome_file: str = "") -> dict:
    """File 'I miei titoli' (.csv) di Mediobanca Premier: un titolo per riga, CTV in euro."""
    df = pd.read_csv(file, sep=";", dtype=str, encoding_errors="replace")
    df.columns = [c.strip() for c in df.columns]
    if not {"Descrizione Titolo", "ISIN", "CTV in Euro"} <= set(df.columns):
        raise ValueError("Non sembra il file 'I miei titoli' di Mediobanca.")
    df = df.dropna(subset=["ISIN"])
    voci = []
    for _, r in df.iterrows():
        desc, isin = str(r["Descrizione Titolo"]).strip(), str(r["ISIN"]).strip()
        # Certificati (basket) -> come Fineco "Azioni, ETF e Certificati"; il resto sono fondi/sicav
        voce = "Azioni ed ETF" if desc.upper().startswith(("BSKT", "CERT")) else "Fondi e Sicav"
        var = str(r.get("Var %", "") or "").strip()
        extra = {"quote": _numero_it(r.get("Q.tà")), "prezzo": _numero_it(r.get("Prezzo Mercato")),
                 "valuta_prezzo": str(r.get("Divisa") or "EUR").strip()}
        voci.append((voce, f"{desc} · {isin}" + (f" · {var}%" if var else ""), _numero_it(r["CTV in Euro"]), "EUR",
                     extra))
    voci.insert(0, ("Liquidità", "Conto corrente (saldo)", 0.0))
    return {"data": date.today(), "voci": voci, "totale_banca": None, "istituto": "Mediobanca Premier",
            "avviso": "Il file contiene solo i titoli: inserisci a mano il saldo del conto corrente nella riga "
                      "Liquidità."}


TITOLI = ("Azioni ed ETF", "Obbligazioni", "Fondi e Sicav")
_TIPO_A_VOCE = {"Azione": "Azioni ed ETF", "ETF": "Azioni ed ETF", "Certificato": "Azioni ed ETF",
                "Obbligazione": "Obbligazioni"}


def _voci_da_posizioni(pos: pd.DataFrame) -> list[tuple]:
    """Posizioni titolo per titolo (export Fineco) come voci del patrimonio."""
    voci = []
    for r in pos.itertuples():
        nome = str(r.prodotto).strip() + (" (PAC)" if r.tipo == "Fondo (PAC)" else "")
        isin = r.isin if isinstance(r.isin, str) and len(r.isin) > 5 else None
        # quote e valore quota quando il file li dà (export Portafoglio; il financial-reporting no). Per le
        # obbligazioni il prezzo è in % del nominale: non è un valore quota, quindi non lo riporto
        q = getattr(r, "quantita", None)
        pz = getattr(r, "prezzo", None)
        extra = {}
        if r.tipo != "Obbligazione" and q and pz and not pd.isna(q) and not pd.isna(pz):
            extra = {"quote": float(q), "prezzo": float(pz), "valuta_prezzo": r.valuta or "EUR"}
        voci.append((_TIPO_A_VOCE.get(r.tipo, "Fondi e Sicav"), f"{nome} · {isin}" if isin else nome,
                     float(r.valore_mercato or 0), "EUR", extra))
    return voci


_IMPORTO = re.compile(r"(?<![\d.])(-?\d{1,3}(?: \d{3})*\.\d{2}) ([A-Z]{3})\b")


def _num(testo: str) -> float:
    return float(testo.replace(" ", "").replace("\u00a0", ""))


def leggi_kh_pdf(file, nome_file: str = "") -> dict:
    """Estratti K&H (Ungheria) in PDF: conto in euro, conto in fiorini, portafoglio titoli."""
    import pypdf

    testo = "\n".join(p.extract_text() or "" for p in pypdf.PdfReader(file).pages)
    if "K&H" not in testo:
        raise ValueError("Non sembra un estratto K&H.")
    voci, giorno = [], None
    if "portfólió" in testo or "Értéknap" in testo:                     # portafoglio titoli
        if m := re.search(r"Értéknap: (\d{4})\.(\d{2})\.(\d{2})", testo):
            giorno = date(int(m[1]), int(m[2]), int(m[3]))
        nomi = {m[2]: m[1].strip() for m in re.finditer(
            r"^(.+?) ([A-Z]{2}[A-Z0-9]{9}\d) [A-Z]{3} [\d. ]+ db$", testo, re.M)}
        righe = testo.splitlines()
        for i, riga in enumerate(righe):
            m = re.match(r"^([A-Z]{2}[A-Z0-9]{9}\d)\b", riga.strip())
            if m and i + 1 < len(righe):
                importi = _IMPORTO.findall(righe[i + 1])
                if len(importi) >= 2:
                    valore, valuta = importi[-2]
                    extra = {}
                    quote = re.match(r"^\s*(\d+(?:\.\d+)?)\s", righe[i + 1])
                    prezzi = re.findall(r"(\d{1,3}(?: \d{3})*\.\d{6}) ([A-Z]{3})", righe[i + 1])
                    if quote and prezzi:
                        extra = {"quote": float(quote[1]), "prezzo": _num(prezzi[-1][0]), "valuta_prezzo": prezzi[-1][1]}
                    voci.append(("Fondi e Sicav", f"{nomi.get(m[1], m[1])} · {m[1]}", _num(valore), valuta, extra))
        visti = set()
        for m in re.finditer(r"^PÉNZ ([A-Z]{3}) (-?[\d ]+(?:\.\d+)?) [A-Z]{3}", testo, re.M):
            if m[1] not in visti:
                visti.add(m[1])
                voci.append(("Liquidità", f"Liquidità del conto titoli ({m[1]})", _num(m[2]), m[1]))
    elif m := re.search(r"CLOSING BALANCE (\d{2})\.(\d{2})\.(\d{4}) : (-?[\d ]+\.\d{2})", testo):  # conto in valuta
        giorno = date(int(m[3]), int(m[2]), int(m[1]))
        valuta = "EUR"
        if v := re.search(r"^(\d{8}-\d{8}-\d{8}) ([A-Z]{3})$", testo, re.M):
            valuta = v[2]
        voci.append(("Liquidità", f"Conto in {valuta}", _num(m[4]), valuta))
    elif m := re.search(r"ZÁRÓEGYENLEG (\d{4})\.(\d{2})\.(\d{2}) : (-?[\d ]+)", testo):   # conto in fiorini
        giorno = date(int(m[1]), int(m[2]), int(m[3]))
        voci.append(("Liquidità", "Conto in fiorini (HUF)", _num(m[4].strip()), "HUF"))
    else:
        raise ValueError("Formato K&H non riconosciuto.")
    return {"data": giorno or date.today(), "voci": voci, "totale_banca": None, "istituto": "K&H"}


def _euro_it(testo: str) -> float:
    return float(testo.replace(".", "").replace(",", "."))


def _comparti_pip(testo: str) -> list[tuple]:
    """Comparti del PIP Generali alla data più recente: (nome, quote, valore quota, valore)."""
    inizio = testo.rfind("individuale\n(Euro)\n")
    fine = testo.find("TOTALE", inizio)
    if inizio < 0 or fine < 0:
        return []
    seg = re.sub(r"\s+", " ", testo[inizio + len("individuale\n(Euro)\n"):fine]).strip()
    n = r"([\d.]+,\d+)"
    out = []
    for m in re.finditer(rf"(.+?) \d+,\d{{2}}% (?:{n} {n} )?([\d.]+,\d{{2}}) \d+,\d{{2}}% (?:{n} {n} )?([\d.]+,\d{{2}})",
                         seg):
        quote, prezzo = (_euro_it(m[5]), _euro_it(m[6])) if m[5] else (None, None)
        out.append((m[1].strip().title().replace("A. G.", "A.G."), quote, prezzo, _euro_it(m[7])))
    return out


def leggi_generali_pdf(file, nome_file: str = "") -> dict:
    """Documenti Generali: riepilogo polizza vita (valore di riscatto), prospetto del fondo pensione PIP
    (posizione individuale), riepilogo polizze LTC (solo copertura: nessun valore nel patrimonio)."""
    import pypdf

    testo = "\n".join(p.extract_text() or "" for p in pypdf.PdfReader(file).pages)
    if "Generali" not in testo:
        raise ValueError("Non sembra un documento Generali.")
    t = re.sub(r"[ \t]+", " ", testo)
    voci, giorno, avviso = [], None, None
    if m := re.search(r"€ ?([\d.]+,\d{2})\s*Posizione\s+individuale\s+al\s+(\d{2})/(\d{2})/(\d{4})", t):
        giorno = date(int(m[4]), int(m[3]), int(m[2]))
        numero = re.search(r"Adesione N\.: ?(\d+)", t)
        prodotto = "GenerAzione Previdente" if "GenerAzione Previdente" in t else "Piano pensionistico"
        nome_pip = f"{prodotto} (PIP n. {numero[1] if numero else '?'})"
        comparti = _comparti_pip(testo)
        # totale versato dall'iscrizione (serve al guadagno per prodotto): lo scrivo sulla prima riga
        versato = re.search(r"€ ?([\d.]+,\d{2})\s*Hai versato", t)
        nota = f" · versato {versato[1]} €" if versato else ""
        if comparti and abs(sum(c[3] for c in comparti) - _euro_it(m[1])) < 1:
            for k, (nome_c, quote, prezzo, valore) in enumerate(comparti):
                extra = {"quote": quote, "prezzo": prezzo, "valuta_prezzo": "EUR"} if quote else {}
                voci.append(("Fondo pensione / TFR", f"{nome_pip} · comparto {nome_c}" + (nota if k == 0 else ""),
                             valore, "EUR", extra))
        else:
            voci.append(("Fondo pensione / TFR", nome_pip + nota, _euro_it(m[1])))
    elif m := re.search(r"Valore di riscatto:\s*€ ?([\d.]+,\d{2})", t):
        nome = re.search(r"Riepilogo della polizza vita (.+?)\s+n° ?(\d+)", re.sub(r"\s+", " ", t))
        quando = re.search(r"alla data del (\d{2})/(\d{2})/(\d{4})", t)
        if quando:
            giorno = date(int(quando[3]), int(quando[2]), int(quando[1]))
        premi = re.search(r"Totale premi versati:\s*€ ?([\d.]+,\d{2})", t)
        dettaglio = (f"{nome[1].strip()} (n. {nome[2]})" if nome else "Polizza vita") + \
            (f" · premi versati {premi[1]} €" if premi else "")
        voci.append(("Polizze", dettaglio, _euro_it(m[1]), "EUR", {"riscatto": _euro_it(m[1])}))
    elif "autosufficienza" in t or "Lungavita" in t:
        nome = re.search(r"Sua polizza (.+?), n\. ?(\d+)", re.sub(r"\s+", " ", t))
        premio = re.search(r"Importo premio (annuale|semestrale)\s*([\d.]+,\d{2})", t)
        avviso = (f"«{nome[1] if nome else 'Polizza LTC'}» n. {nome[2] if nome else '?'} è una copertura per la "
                  "non autosufficienza (LTC): non ha valore di riscatto, quindi non entra nel patrimonio. Il premio"
                  + (f" ({premio[1]} {premio[2]} €)" if premio else "") + " è una spesa (categoria Assicurazioni).")
    else:
        raise ValueError("Documento Generali non riconosciuto.")
    if m := re.search(r"Documento generato il (\d{2})/(\d{2})/(\d{4})", t):
        giorno = giorno or date(int(m[3]), int(m[2]), int(m[1]))
    return {"data": giorno or date.today(), "voci": voci, "totale_banca": None, "istituto": "Generali",
            "avviso": avviso}


ISTITUTO_ANIMA = "Fondo pensione Arti & Mestieri (Anima)"


def leggi_anima_pdf(file, nome_file: str = "") -> dict:
    """Prospetto annuale del fondo pensione aperto Arti & Mestieri (Anima SGR): posizione individuale."""
    import pypdf

    testo = "\n".join(p.extract_text() or "" for p in pypdf.PdfReader(file).pages)
    posizioni = re.findall(r"Posizione individuale al (\d{2})/(\d{2})/(\d{4}) ([\d.]+,\d{2})", testo)
    if not posizioni:
        raise ValueError("Nel prospetto non trovo la posizione individuale.")
    g, mm, a, valore = max(posizioni, key=lambda x: (x[2], x[1], x[0]))
    comparto = re.search(r"^([A-Z][A-Z0-9 +]+?) 100,00%", testo, re.M)
    riga_q = re.search(r"^[A-Z][A-Z0-9 +]+? \d+,\d{2}% [\d.]+,\d+ [\d.]+,\d+ [\d.]+,\d{2} \d+,\d{2}% "
                       r"([\d.]+,\d+) ([\d.]+,\d+) ([\d.]+,\d{2})$", testo, re.M)
    codice = re.search(r"Codice di iscrizione: ?(\d+)", testo)
    versato = re.search(r"=\s*€\s*([\d.]+,\d{2})\s*€\s*-?[\d.]+,\d{2}\s*€\s*-?[\d.]+,\d{2}\s*€\s*[\d.]+,\d{2}\s*"
                        r"Hai versato", re.sub(r"\s+", " ", testo))
    dettaglio = "Arti & Mestieri" + (f" · comparto {comparto[1].strip().title()}" if comparto else "") + \
        (f" (iscrizione n. {codice[1]})" if codice else "") + (f" · versato {versato[1]} €" if versato else "")
    extra = {"quote": _euro_it(riga_q[1]), "prezzo": _euro_it(riga_q[2]), "valuta_prezzo": "EUR"} if riga_q else {}
    return {"data": date(int(a), int(mm), int(g)),
            "voci": [("Fondo pensione / TFR", dettaglio, _euro_it(valore), "EUR", extra)],
            "totale_banca": None, "istituto": ISTITUTO_ANIMA,
            "avviso": "Il prospetto è annuale: durante l'anno puoi aggiornare il valore a mano con la posizione "
                      "che vedi sul sito del fondo (scegli questo istituto, la tabella si compila con i valori "
                      "precedenti e cambi solo l'importo)."}


def _normalizza(v) -> tuple:
    """(tipo, dettaglio, importo[, valuta[, extra]]) -> sempre 5 elementi."""
    v = tuple(v)
    if len(v) == 3:
        v = v + ("EUR",)
    if len(v) == 4:
        v = v + ({},)
    return v


def leggi_file_patrimonio(file, nome_file: str) -> dict:
    """Riconosce il formato del file (Fineco .xls, Mediobanca .csv, K&H .pdf).
    Le voci ritornate sono (tipo, dettaglio, importo, valuta)."""
    if nome_file.lower().endswith(".pdf"):
        import pypdf
        prima = pypdf.PdfReader(file).pages[0].extract_text() or ""
        file.seek(0)
        if "Generali" in prima or "GENERALI" in prima:
            dati = leggi_generali_pdf(file, nome_file)
        elif "ARTI & MESTIERI" in prima.upper() or "ANIMA" in prima.upper():
            dati = leggi_anima_pdf(file, nome_file)
        else:
            dati = leggi_kh_pdf(file, nome_file)
    elif nome_file.lower().endswith(".csv"):
        from modules import _pat_posizioni as posizioni
        dati = leggi_mediobanca_titoli(file, nome_file)
        dati["completo"] = True        # tutto il portafoglio: ciò che manca è stato venduto
        file.seek(0)
        dati["posizioni"] = posizioni.leggi_mediobanca_posizioni(file)   # costo e guadagno per prodotto
    else:
        from modules import _pat_posizioni as posizioni
        pos = None
        file.seek(0)
        if "Posizioni Aperte" in pd.ExcelFile(file).sheet_names:      # «financial-reporting» (dossier Advice)
            file.seek(0)
            pos = posizioni.leggi_fineco_reporting(file)
        else:
            file.seek(0)
            try:                                                          # «portafoglio-export» (titolo per titolo)
                pos = posizioni.leggi_fineco_portafoglio(file)
            except (StopIteration, KeyError, ValueError):
                pos = None
        file.seek(0)
        if pos is not None:
            dati = {"data": date.today(), "voci": _voci_da_posizioni(pos), "totale_banca": None,
                    "istituto": "Fineco", "posizioni": pos, "titoli": True}
        else:
            dati = leggi_fineco(file, nome_file)
            dati["istituto"] = "Fineco"
            dati["completo"] = True
    dati["voci"] = [_normalizza(v) for v in dati["voci"]]
    return dati


def completa_quote(istituto: str, voci: list[tuple]) -> tuple[list[tuple], list[str]]:
    """Se il file dà solo il controvalore di un prodotto per cui avevi già inserito le quote (es. il P-Plan nel
    file Fineco), tengo le quote e ricavo il valore quota = controvalore / quote."""
    precedenti = {(v[0], v[1] or ""): v[4] for v in voci_ultima_fotografia(istituto)}
    nuove, completati = [], []
    for v in voci:
        extra = dict(v[4]) if len(v) > 4 and v[4] else {}
        prima = precedenti.get((v[0], v[1] or ""), {})
        q = _f(prima.get("quote"))
        if not _f(extra.get("quote")) and q and _f(v[2]) and (prima.get("valuta_prezzo") or v[3]) == v[3]:
            extra.update({"quote": q, "prezzo": round(float(v[2]) / q, 4), "valuta_prezzo": v[3]})
            completati.append(v[1] or v[0])
        nuove.append((v[0], v[1], v[2], v[3], extra))
    return nuove, completati


def _chiave_prodotto(dettaglio) -> str:
    """Nome del prodotto senza numeri di polizza, comparti, note: per riconoscerlo tra un aggiornamento e l'altro
    (es. «7S09C CLIENT (n. 71236081) · premi versati …» e «Generali 7S09C CLIENT (premi versati)»)."""
    d = str(dettaglio or "").split(" · ")[0]
    d = re.sub(r"\(.*?\)", " ", d)
    d = re.sub(r"\bgenerali\b", " ", d, flags=re.I)
    return " ".join(d.lower().split())


def mantieni_precedenti(istituto: str, voci: list[tuple]) -> tuple[list[tuple], list[str]]:
    """Aggiunge alle voci lette dai file quelle dell'ultimo aggiornamento che i file non contengono (un estratto
    non caricato non deve far sparire il prodotto). Ritorna le voci complete e i nomi di quelle mantenute."""
    nuove = {(v[0], _chiave_prodotto(v[1])) for v in voci}
    tenute, nomi = [], []
    for v in voci_ultima_fotografia(istituto):
        if (v[0], _chiave_prodotto(v[1])) not in nuove:
            tenute.append(v)
            nomi.append(v[1] or v[0])
    return voci + tenute, nomi


def _unisci_titoli_fineco(letti: list[dict]) -> tuple[list[dict], str | None]:
    """Fineco: i file titolo per titolo (portafoglio, financial-reporting) prendono il posto dei totali per dossier
    del file *Patrimonio totale*, da cui restano conto, P-Plan e operazioni in corso. Senza *Patrimonio totale*
    conto e P-Plan si riprendono dall'ultimo aggiornamento."""
    titoli = [x for x in letti if x.get("titoli")]
    if not titoli:
        return letti, None
    totali = [x for x in letti if not x.get("titoli")]
    somma_titoli = sum(v[2] for x in titoli for v in x["voci"])
    if totali:
        base = totali[0]
        aggregati = [v for v in base["voci"] if v[0] in TITOLI]
        resto = [v for v in base["voci"] if v[0] not in TITOLI]
        diff = somma_titoli - sum(v[2] or 0 for v in aggregati)
        avviso = (f"Titoli presi dai file titolo per titolo ({_euro(somma_titoli)}) al posto dei totali per dossier "
                  f"del *Patrimonio totale*" + (f" (differenza {_euro(diff)}: i file hanno date o prezzi diversi)"
                                                 if abs(diff) > 1 else ", che coincidono") + ".")
        totale_banca = base["totale_banca"]
    else:
        resto = [v for v in voci_ultima_fotografia("Fineco") if v[0] not in TITOLI]
        avviso = ("Conto, P-Plan e altre voci senza titoli sono ripresi dall'ultimo aggiornamento Fineco: per "
                  "aggiornarli carica insieme anche il *Patrimonio totale*.")
        totale_banca = None
    unito = {"data": max(x["data"] for x in letti), "istituto": "Fineco", "completo": True,
             "voci": [_normalizza(v) for v in resto] + [v for x in titoli for v in x["voci"]],
             "totale_banca": totale_banca, "posizioni": pd.concat([x["posizioni"] for x in titoli],
                                                                   ignore_index=True)}
    if len(titoli) == 1:
        avviso += (" Hai caricato un solo file titolo per titolo: se hai due dossier (principale e Advice), "
                   "caricali **insieme**, altrimenti i titoli dell'altro spariscono da questa fotografia.")
    return [unito], avviso


def leggi_files_patrimonio(files) -> dict:
    """Più file dello stesso istituto (es. K&H: conto EUR + conto HUF + titoli) diventano un solo aggiornamento."""
    letti = [leggi_file_patrimonio(f, f.name) for f in files]
    avviso_titoli = None
    if {x["istituto"] for x in letti} == {"Fineco"}:
        letti, avviso_titoli = _unisci_titoli_fineco(letti)
    istituti_letti = {x["istituto"] for x in letti}
    if len(istituti_letti) > 1:
        raise ValueError("I file sono di istituti diversi (" + ", ".join(sorted(istituti_letti)) +
                         "): caricali uno alla volta.")
    unito = {"data": max(x["data"] for x in letti), "voci": [v for x in letti for v in x["voci"]],
             "totale_banca": letti[0]["totale_banca"] if len(letti) == 1 else None,
             "istituto": letti[0]["istituto"], "completo": any(x.get("completo") for x in letti),
             "avviso": " ".join([x["avviso"] for x in letti if x.get("avviso")] +
                                ([avviso_titoli] if avviso_titoli else [])) or None,
             "posizioni": (pd.concat([x["posizioni"] for x in letti if x.get("posizioni") is not None],
                                     ignore_index=True)
                           if any(x.get("posizioni") is not None for x in letti) else None)}
    date_diverse = sorted({x["data"] for x in letti})
    if len(date_diverse) > 1:
        unito["avviso"] = ((unito["avviso"] or "") + " I file hanno date diverse (" +
                           ", ".join(f"{d:%d/%m/%Y}" for d in date_diverse) + "): uso la più recente.").strip()
    return unito


# --------------------------------------------------------------------------
# Dati
# --------------------------------------------------------------------------
def istituti() -> list[dict]:
    return db.leggi("SELECT * FROM pat_istituti ORDER BY ordine, nome")


def valori_df() -> pd.DataFrame:
    df = db.leggi_df("""SELECT v.*, i.nome AS istituto FROM pat_valori v
                        JOIN pat_istituti i ON i.id=v.istituto_id""")
    df["data"] = pd.to_datetime(df["data"])
    return df


def ultima_fotografia(df: pd.DataFrame) -> pd.DataFrame:
    """Valori più recenti di ogni istituto; le voci in valuta estera sono rivalutate al cambio BCE di oggi."""
    if df.empty:
        return df
    ultime = df.groupby("istituto_id")["data"].max().rename("ultima")
    x = df.join(ultime, on="istituto_id")
    x = x[x["data"] == x["ultima"]].drop(columns="ultima").copy()
    estere = x["valuta"].fillna("EUR") != "EUR"
    for i in x[estere].index:
        cambio, _ = tasso(x.at[i, "valuta"])
        if cambio and not pd.isna(x.at[i, "importo_valuta"]):
            x.at[i, "valore"] = x.at[i, "importo_valuta"] / cambio
            if "controvalore" in x:
                x.at[i, "controvalore"] = x.at[i, "valore"]
    return x


def storico_totale(df: pd.DataFrame) -> pd.DataFrame:
    """Patrimonio totale a ogni data di aggiornamento (per gli istituti non aggiornati quel giorno
    vale l'ultimo valore noto)."""
    if df.empty:
        return pd.DataFrame(columns=["data", "totale"])
    per_ist = df.groupby(["data", "istituto"])["valore"].sum().unstack().sort_index().ffill().fillna(0)
    return per_ist.sum(axis=1).rename("totale").reset_index()


def patrimonio_totale() -> tuple[float, date | None]:
    df = valori_df()
    if df.empty:
        return 0.0, None
    u = ultima_fotografia(df)
    return float(u["valore"].sum()), u["data"].max().date()


def _f(x) -> float | None:
    try:
        x = float(x)
    except (TypeError, ValueError):
        return None
    return None if pd.isna(x) or x == 0 else x


def salva_fotografia(istituto: str, data_val: date, voci: list[tuple], origine: str,
                     cambi_manuali: dict | None = None) -> None:
    """voci = (tipo, dettaglio, importo, valuta[, extra]); extra può contenere quote, prezzo, valuta_prezzo e
    riscatto. Gli importi in valuta sono convertiti al cambio BCE. Se il valore di riscatto è inferiore al
    controvalore, nel patrimonio entra il riscatto (la differenza resta visibile nel dettaglio prodotti)."""
    righe = []
    for voce in voci:
        tipo, dett, importo, valuta = voce[:4]
        extra = voce[4] if len(voce) > 4 and voce[4] else {}
        quote, prezzo = _f(extra.get("quote")), _f(extra.get("prezzo"))
        valuta = valuta or "EUR"
        valuta_prezzo = extra.get("valuta_prezzo") or valuta
        if not _f(importo) and quote and prezzo and valuta_prezzo == valuta:
            importo = round(quote * prezzo, 2)
        if not _f(importo):
            continue
        cambio = 1.0 if valuta == "EUR" else (cambi_manuali or {}).get(valuta) or tasso(valuta)[0]
        if not cambio:
            raise ValueError(f"Manca il cambio EUR/{valuta}.")
        controvalore = round(float(importo) / cambio, 2)
        riscatto = _f(extra.get("riscatto"))
        riscatto = round(riscatto / cambio, 2) if riscatto else None
        valore = min(controvalore, riscatto) if riscatto else controvalore
        righe.append((tipo, dett or None, valore, valuta, float(importo), None if valuta == "EUR" else cambio,
                      quote, prezzo, valuta_prezzo if quote else None, controvalore, riscatto))
    with db.connessione() as conn:
        conn.execute("INSERT OR IGNORE INTO pat_istituti (nome) VALUES (?)", (istituto.strip(),))
        iid = conn.execute("SELECT id FROM pat_istituti WHERE nome=?", (istituto.strip(),)).fetchone()[0]
        conn.execute("DELETE FROM pat_valori WHERE istituto_id=? AND data=?", (iid, data_val.isoformat()))
        conn.executemany("""INSERT INTO pat_valori (istituto_id, data, voce, dettaglio, valore, valuta,
                            importo_valuta, cambio, quote, prezzo, valuta_prezzo, controvalore, riscatto, origine)
                            VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                         [(iid, data_val.isoformat(), *r, origine) for r in righe])


def voci_ultima_fotografia(istituto: str) -> list[tuple]:
    """Ultima fotografia di un istituto nel formato di salva_fotografia (per ricopiarla con modifiche)."""
    righe = db.leggi("""SELECT v.* FROM pat_valori v JOIN pat_istituti i ON i.id=v.istituto_id
                        WHERE i.nome=? AND v.data=(SELECT MAX(data) FROM pat_valori WHERE istituto_id=i.id)
                        ORDER BY v.id""", (istituto,))
    return [(r["voce"], r["dettaglio"], r["importo_valuta"] if r["importo_valuta"] is not None else r["valore"],
             r["valuta"] or "EUR",
             {"quote": r["quote"], "prezzo": r["prezzo"], "valuta_prezzo": r["valuta_prezzo"],
              "riscatto": (r["riscatto"] * (r["cambio"] or 1)) if r["riscatto"] else None}) for r in righe]


# --------------------------------------------------------------------------
# Interfaccia
# --------------------------------------------------------------------------
def _riepilogo(df: pd.DataFrame) -> None:
    u = ultima_fotografia(df)
    tot = u["valore"].sum()
    st_tot = storico_totale(df)
    delta = None
    if len(st_tot) > 1:
        diff = st_tot["totale"].iloc[-1] - st_tot["totale"].iloc[-2]
        delta = f"{'+' if diff >= 0 else '−'}{_euro0(abs(diff))} dall'aggiornamento del " \
                f"{st_tot['data'].iloc[-2]:%d/%m/%Y}"
    c = st.columns([1.3, 1, 1])
    c[0].metric("🏦 Patrimonio totale", _euro0(tot), delta)
    liq = u[u["voce"] == "Liquidità"]["valore"].sum()
    c[1].metric(f"💧 Liquidità · {liq / tot:.0%}", _euro0(liq))
    c[2].metric(f"📈 Investito · {(tot - liq) / tot:.0%}", _euro0(tot - liq))

    per_voce = u.groupby("voce")["valore"].sum().reindex(VOCI).dropna().reset_index()
    per_voce["quota"] = per_voce["valore"] / tot
    torta = alt.Chart(per_voce).mark_arc(innerRadius=60).encode(
        theta="valore:Q",
        color=alt.Color("voce:N", scale=alt.Scale(domain=VOCI, range=COLORI), legend=alt.Legend(title=None)),
        tooltip=[alt.Tooltip("voce:N", title="Tipo"), alt.Tooltip("valore:Q", title="€", format=",.0f"),
                 alt.Tooltip("quota:Q", title="Quota", format=".1%")])
    tab = u.pivot_table(index="voce", columns="istituto", values="valore", aggfunc="sum")
    tab = tab.reindex([v for v in VOCI if v in tab.index])
    if tab.shape[1] > 1:
        tab["Totale"] = tab.sum(axis=1)
    tab.loc["TOTALE"] = tab.sum()
    date_agg = u.groupby("istituto")["data"].max().dt.strftime("%d/%m/%Y")
    st.html(_tabella_istituti(tab, date_agg))

    c1, c2 = st.columns([2, 3])
    c1.markdown("##### Composizione")
    c1.altair_chart(torta.properties(height=260), width="stretch")
    c2.markdown("##### Andamento del patrimonio")
    if len(st_tot) < 2:
        c2.caption("Il grafico comparirà dal prossimo aggiornamento: ogni volta che carichi i valori "
                   "di un istituto si aggiunge un punto.")
    else:
        linea = alt.Chart(st_tot).mark_line(point=True, color="#1b2440").encode(
            x=alt.X("data:T", title=None, axis=alt.Axis(format="%d/%m/%y")),
            y=alt.Y("totale:Q", title="€", scale=alt.Scale(zero=False), axis=alt.Axis(format=",.0f")),
            tooltip=[alt.Tooltip("data:T", format="%d/%m/%Y"), alt.Tooltip("totale:Q", format=",.0f")])
        c2.altair_chart(linea.properties(height=260), width="stretch")

    _prodotti(u)


def _tabella_istituti(tab: pd.DataFrame, date_agg: pd.Series) -> str:
    """Tabella tipo × istituto in HTML: colonne strette della stessa larghezza, intestazioni su più righe
    (nome dell'istituto e data dell'aggiornamento), scorrimento orizzontale se le colonne sono tante."""
    from html import escape
    intest = ['<th class="pt-tipo">Tipo</th>']
    for k in tab.columns:
        data = f'<span class="pt-data">{date_agg[k]}</span>' if k in date_agg else ""
        intest.append(f'<th class="{"pt-tot" if k == "Totale" else ""}">{escape(str(k))}{data}</th>')
    righe = []
    for voce, r in tab.iterrows():
        classe = ' class="pt-totale"' if voce == "TOTALE" else ""
        celle = "".join(f'<td class="{"pt-tot" if k == "Totale" else ""}">{"" if pd.isna(v) else _euro0(v)}</td>'
                        for k, v in r.items())
        righe.append(f'<tr{classe}><td class="pt-tipo">{escape(str(voce))}</td>{celle}</tr>')
    return f"""<style>
      .pt-wrap {{ overflow-x: auto; max-width: 100%; width: fit-content;
                  border: 1px solid rgba(49,51,63,.12); border-radius: .5rem; }}
      .pt {{ border-collapse: collapse; font-size: .875rem; font-family: "Source Sans Pro", sans-serif;
             width: max-content; }}
      .pt th, .pt td {{ padding: .45rem .7rem; border-bottom: 1px solid rgba(49,51,63,.08); }}
      .pt th {{ width: 7.5rem; min-width: 7.5rem; max-width: 7.5rem; white-space: normal; text-align: right;
                vertical-align: bottom; font-weight: 600; color: #444; background: #fafafa; line-height: 1.25; }}
      .pt td {{ text-align: right; white-space: nowrap; font-variant-numeric: tabular-nums; }}
      .pt .pt-tipo {{ text-align: left; width: 10.5rem; min-width: 10.5rem; max-width: 10.5rem;
                      position: sticky; left: 0; background: #fff; }}
      .pt th.pt-tipo {{ background: #fafafa; }}
      .pt .pt-data {{ display: block; font-weight: 400; font-size: .78rem; color: #888; margin-top: .15rem; }}
      .pt .pt-tot {{ background: #faf4f6; }}
      .pt tr.pt-totale td {{ font-weight: 700; border-top: 2px solid rgba(123,30,58,.35); border-bottom: none; }}
    </style>
    <div class="pt-wrap"><table class="pt"><thead><tr>{"".join(intest)}</tr></thead>
    <tbody>{"".join(righe)}</tbody></table></div>"""


def _tabella_raggruppata(x: pd.DataFrame, chiave: str, it, aperto: bool) -> str:
    """Tabella in stile Excel: una riga di totale per istituto con ➕/➖ per mostrare o nascondere i prodotti."""
    import html as h
    sigla = re.sub(r"\W", "", chiave)[:12] or "c"
    colonne = ["Quote", "Valore quota", "Controvalore €", "Riscatto €", "Nel patrimonio €", "Differenza €",
               "Aggiornato al"]
    stile = f"""<style>
      .tg-{sigla} {{ overflow-x: auto; }}
      .tg-{sigla} table {{ border-collapse: collapse; width: 100%; font-size: .9rem; }}
      .tg-{sigla} th {{ text-align: left; font-weight: 500; color: #6b6b6b; padding: .45rem .6rem;
                       border-bottom: 1px solid #e6e6e6; white-space: nowrap; background: #fafafa; }}
      .tg-{sigla} td {{ padding: .4rem .6rem; border-bottom: 1px solid #f0f0f0; white-space: nowrap; }}
      .tg-{sigla} td.n, .tg-{sigla} th.n {{ text-align: right; }}
      .tg-{sigla} tr.gr td {{ background: #f6f1f3; font-weight: 600; color: #1b2440; }}
      .tg-{sigla} tr.gr label {{ cursor: pointer; display: inline-flex; gap: .45rem; align-items: center; }}
      .tg-{sigla} .segno {{ display: inline-block; width: 1.1rem; height: 1.1rem; line-height: 1rem; text-align: center;
                           border: 1px solid #7B1E3A; border-radius: .25rem; color: #7B1E3A; font-weight: 700; }}
      .tg-{sigla} tr.pr td:first-child {{ padding-left: 2.1rem; white-space: normal; min-width: 18rem; }}
      .tg-{sigla} tr.pr.rosso td.r {{ background: #fde2e1; color: #8a1c1c; }}
      .tg-{sigla} input {{ display: none; }}
      .tg-{sigla} .meno {{ display: none; }}
    """
    righe, regole = [], []
    for k, (ist, g) in enumerate(x.groupby("istituto", sort=True)):
        gid = f"{sigla}g{k}"
        regole.append(f"#{gid}:checked ~ table tr.{gid} {{ display: table-row; }} "
                      f"#{gid}:checked ~ table label[for={gid}] .piu {{ display: none; }} "
                      f"#{gid}:checked ~ table label[for={gid}] .meno {{ display: inline; }} "
                      f".tg-{sigla} tr.{gid} {{ display: none; }}")
        diff = g["differenza"].sum(min_count=1)
        righe.append((gid, f"<tr class='gr'><td><label for='{gid}'><span class='segno'><span class='piu'>+</span>"
                           f"<span class='meno'>−</span></span>{h.escape(ist)} "
                           f"<span style='font-weight:400;color:#6b6b6b'>({len(g)})</span></label></td>"
                           f"<td class='n'></td><td class='n'></td><td class='n'>{it(g['controvalore'].sum())}</td>"
                           f"<td class='n'>{it(g['riscatto'].sum(min_count=1))}</td>"
                           f"<td class='n'>{it(g['valore'].sum())}</td><td class='n'>{it(diff)}</td>"
                           f"<td>{g['data'].max():%d/%m/%Y}</td></tr>"))
        for r in g.itertuples():
            vq = it(r.prezzo, 6) + ("" if pd.isna(r.prezzo) or (r.valuta_prezzo or "EUR") == "EUR"
                                    else f" {r.valuta_prezzo}")
            rosso = " rosso" if not pd.isna(r.differenza) else ""
            nome = r.dettaglio if isinstance(r.dettaglio, str) and r.dettaglio.strip() else (
                "Conto corrente" if r.voce == "Liquidità" else r.voce)
            righe.append((gid, f"<tr class='pr {gid}{rosso}'><td>{h.escape(nome)}</td>"
                               f"<td class='n'>{it(r.quote, 6)}</td><td class='n'>{vq}</td>"
                               f"<td class='n'>{it(r.controvalore)}</td><td class='n r'>{it(r.riscatto)}</td>"
                               f"<td class='n r'>{it(r.valore)}</td><td class='n r'>{it(r.differenza)}</td>"
                               f"<td>{r.data:%d/%m/%Y}</td></tr>"))
    gruppi = list(dict.fromkeys(g for g, _ in righe))
    inputs = "".join(f"<input type='checkbox' id='{g}'{' checked' if aperto else ''}>" for g in gruppi)
    testa = "<tr><th>Prodotto</th>" + "".join(f"<th class='n'>{c}</th>" if c != "Aggiornato al" else f"<th>{c}</th>"
                                              for c in colonne) + "</tr>"
    corpo = "".join(r for _, r in righe)
    totale = (f"<tr class='gr'><td>Totale</td><td></td><td></td><td class='n'>{it(x['controvalore'].sum())}</td>"
              f"<td class='n'>{it(x['riscatto'].sum(min_count=1))}</td><td class='n'>{it(x['valore'].sum())}</td>"
              f"<td class='n'>{it(x['differenza'].sum(min_count=1))}</td><td></td></tr>")
    return (stile + " ".join(regole) + "</style>" + f"<div class='tg-{sigla}'>{inputs}<table>{testa}{corpo}"
            f"{totale}</table></div>")


def _prodotti(u: pd.DataFrame) -> None:
    """Dettaglio dei singoli prodotti per categoria, con quote, valore quota e riscatto."""
    st.markdown("##### 📦 Dettaglio prodotti")
    d = u.copy()
    for k in ("quote", "prezzo", "controvalore", "riscatto"):
        if k not in d:
            d[k] = None
    d["controvalore"] = d["controvalore"].fillna(d["valore"])
    d["differenza"] = (d["valore"] - d["controvalore"]).where(d["riscatto"].notna())
    d.loc[d["differenza"].abs() < 0.01, "differenza"] = None
    categorie = [c for c in VOCI if c in set(d["voce"])] + sorted(set(d["voce"]) - set(VOCI))
    tot_cat = d.groupby("voce")["valore"].sum()
    scelta = st.segmented_control("Categoria", categorie, default=categorie[0] if categorie else None,
                                  key="pp_cat", label_visibility="collapsed",
                                  format_func=lambda c: f"{c} · {_euro0(tot_cat.get(c, 0))}")
    if not scelta:
        return
    x = d[d["voce"] == scelta].sort_values(["istituto", "valore"], ascending=[True, False])
    def it(v, dec=2):
        if v is None or pd.isna(v):
            return ""
        testo = f"{v:,.{dec}f}".replace(",", "X").replace(".", ",").replace("X", ".")
        return testo.rstrip("0").rstrip(",") if dec > 2 else testo

    x = x.copy()
    for k in ("quote", "prezzo", "riscatto", "differenza"):
        x[k] = pd.to_numeric(x[k], errors="coerce")
    tutto_aperto = st.toggle("Mostra tutti i prodotti", value=False, key=f"pp_aperto_{scelta}",
                             help="Spento: un totale per istituto, apri con ➕ quelli che ti interessano")
    st.html(_tabella_raggruppata(x, scelta, it, tutto_aperto))
    ridotti = x[x["differenza"].notna()]
    if len(ridotti):
        st.caption(f"🟥 Per {len(ridotti)} prodotti il valore di riscatto è inferiore al controvalore: nel patrimonio "
                   f"entra il riscatto (differenza totale {_euro(ridotti['differenza'].sum())}).")
    st.markdown(f"Totale **{scelta}**: **{_euro(x['valore'].sum())}**")

    with st.expander("✏️ Aggiorna a mano quote, valore quota o riscatto"):
        st.caption("Modifica i valori e salva: per ogni istituto toccato viene registrato un nuovo aggiornamento "
                   "con la data di oggi (le altre voci restano invariate). Per i prodotti senza quote puoi "
                   "aggiornare direttamente il controvalore.")
        ed = pd.DataFrame({"Prodotto": x["dettaglio"].fillna("").values, "Istituto": x["istituto"].values,
                           "Quote": x["quote"].astype(float).values, "Valore quota": x["prezzo"].astype(float).values,
                           "Controvalore": pd.to_numeric(x["importo_valuta"].fillna(x["controvalore"]),
                                                         errors="coerce").values,
                           "Valuta": x["valuta"].fillna("EUR").values,
                           "Riscatto": x["riscatto"].astype(float).values})
        nuovo = st.data_editor(ed, hide_index=True, width="stretch", key=f"pp_edq_{scelta}",
                               disabled=["Istituto", "Prodotto", "Valuta"],
                               column_config={"Prodotto": st.column_config.TextColumn("Prodotto", width=320),
                                              "Quote": st.column_config.NumberColumn("Quote", format="localized",
                                                                                     step=0.000001),
                                              "Valore quota": st.column_config.NumberColumn(
                                                  "Valore quota", format="localized", step=0.000001),
                                              "Controvalore": st.column_config.NumberColumn(
                                                  "Controvalore", format="localized", step=0.01,
                                                  help="Ricalcolato da quote × valore quota se li modifichi"),
                                              "Riscatto": st.column_config.NumberColumn("Riscatto", format="localized",
                                                                                        step=0.01)})
        cambiate = [i for i in range(len(ed)) if any(
            not ((pd.isna(ed.iloc[i][k]) and pd.isna(nuovo.iloc[i][k])) or ed.iloc[i][k] == nuovo.iloc[i][k])
            for k in ("Quote", "Valore quota", "Controvalore", "Riscatto"))]
        if st.button(f"💾 Salva {len(cambiate)} modifiche" if cambiate else "💾 Salva", disabled=not cambiate,
                     key=f"pp_salvaq_{scelta}"):
            for ist in sorted({ed.iloc[i]["Istituto"] for i in cambiate}):
                voci = voci_ultima_fotografia(ist)
                for i in cambiate:
                    if ed.iloc[i]["Istituto"] != ist:
                        continue
                    r_old, r_new = ed.iloc[i], nuovo.iloc[i]
                    q, pz = _f(r_new["Quote"]), _f(r_new["Valore quota"])
                    quote_cambiate = (_f(r_old["Quote"]), _f(r_old["Valore quota"])) != (q, pz)
                    importo = round(q * pz, 2) if (q and pz and quote_cambiate) else _f(r_new["Controvalore"])
                    for k, vv in enumerate(voci):
                        if vv[0] == scelta and (vv[1] or "") == r_old["Prodotto"]:
                            extra = dict(vv[4])
                            extra.update({"quote": q, "prezzo": pz, "riscatto": _f(r_new["Riscatto"])})
                            if q and not extra.get("valuta_prezzo"):
                                extra["valuta_prezzo"] = vv[3]
                            voci[k] = (vv[0], vv[1], importo, vv[3], extra)
                            break
                salva_fotografia(ist, date.today(), voci, "aggiornamento manuale quote")
            st.session_state.setdefault("_pat_flash", []).append(
                (f"Valori aggiornati al {date.today():%d/%m/%Y}", "🏦"))
            st.rerun()


def _aggiorna() -> None:
    st.markdown("##### ✏️ Aggiorna il patrimonio di un istituto")
    v = st.session_state.setdefault("pp_v", 0)
    nomi = [i["nome"] for i in istituti()]
    NUOVO = "➕ Nuovo istituto…"
    c1, c2 = st.columns([2, 1])
    scelta = c1.selectbox("Istituto", nomi + [NUOVO], key=f"pp_ist_{v}",
                          index=nomi.index("Fineco") if "Fineco" in nomi else len(nomi))
    nome = scelta
    if scelta == NUOVO:
        nome = c1.text_input("Nome del nuovo istituto", key=f"pp_nuovo_{v}",
                             placeholder="es. Fineco, K&H, Wise, Fondo pensione…").strip()

    st.caption("Carica i file della banca e i valori si compilano da soli: **Fineco** → *Patrimonio totale* "
               "(.xls) **insieme** al *Portafoglio* del dossier principale (portafoglio-export.xls) e al "
               "*financial-reporting* del dossier Advice (.xls): i titoli entrano uno per uno, con costo e guadagno; "
               "**Mediobanca Premier** → *I miei titoli* (.csv); **K&H** → estratti PDF del conto in euro, "
               "del conto in fiorini e del conto titoli (anche tutti insieme); **Generali** → riepiloghi PDF delle "
               "polizze e prospetto del fondo pensione (anche tutti insieme); **fondo Arti & Mestieri** → prospetto "
               "annuale PDF di Anima. Per gli altri istituti inserisci i "
               "valori a mano nella tabella. Gli importi in valuta estera sono convertiti in euro al cambio BCE e "
               "rivalutati ogni giorno.")
    files = st.file_uploader("File del patrimonio (facoltativi)", type=["xls", "xlsx", "csv", "pdf"],
                             accept_multiple_files=True, key=f"pp_file_{v}")
    letto = None
    if files:
        try:
            letto = leggi_files_patrimonio(files)
            if nome != letto["istituto"]:
                st.info(f"I file sono di **{letto['istituto']}**: i valori verranno salvati per questo istituto.")
            nome = letto["istituto"]
            letto["voci"], completati = completa_quote(nome, letto["voci"])
            if not letto.get("completo"):
                letto["voci"], tenute = mantieni_precedenti(nome, letto["voci"])
                if tenute:
                    st.info("Ho mantenuto dall'ultimo aggiornamento i prodotti per cui non hai caricato un "
                            "documento: **" + "**, **".join(tenute) + "**. Restano con il valore precedente "
                            "finché non carichi il loro estratto; se un prodotto non lo hai più, elimina la riga "
                            "nella tabella prima di salvare.")
            if completati:
                st.info("Quote riprese dall'aggiornamento precedente (valore quota ricalcolato dal controvalore) "
                        "per: " + ", ".join(completati) + ". Se nel frattempo hai versato, correggi le quote "
                        "nella tabella.")
            if letto.get("avviso"):
                st.info(letto["avviso"])
        except Exception as e:
            st.error(f"Non riesco a leggere i file: {e}")
    data_val = c2.date_input("Valori al", value=letto["data"] if letto else date.today(), format="DD/MM/YYYY",
                             key=f"pp_data_{v}_{letto['data'] if letto else ''}")

    colonne = ["Tipo", "Dettaglio", "Quote", "Valore quota", "Valuta quota", "Importo", "Valuta", "Riscatto"]

    def _riga(v):
        x = v[4] if len(v) > 4 and v[4] else {}
        return (v[0], v[1], _f(x.get("quote")), _f(x.get("prezzo")),
                x.get("valuta_prezzo") or (v[3] if _f(x.get("quote")) else None), v[2], v[3] or "EUR",
                _f(x.get("riscatto")))

    if letto:
        base = pd.DataFrame([_riga(v) for v in letto["voci"]], columns=colonne)
    else:
        base = pd.DataFrame([_riga(v) for v in voci_ultima_fotografia(nome)]
                            or [("Liquidità", "", None, None, None, 0.0, "EUR", None)], columns=colonne)
    st.caption("**Quote** e **Valore quota** sono facoltativi: se li compili, l'importo è ricalcolato "
               "(quote × valore quota, quando la valuta coincide). **Riscatto**: per polizze e fondi pensione, se "
               "inferiore all'importo nel patrimonio entra il valore di riscatto.")
    for k in ("Quote", "Valore quota", "Importo", "Riscatto"):
        base[k] = pd.to_numeric(base[k], errors="coerce")
    tabella = st.data_editor(base, num_rows="dynamic", hide_index=True, width="stretch",
                             key=f"pp_tab_{v}_{nome}_{len(files or [])}",
                             column_config={"Tipo": st.column_config.SelectboxColumn("Tipo", options=VOCI,
                                                                                     required=True),
                                            "Dettaglio": st.column_config.TextColumn("Dettaglio (facoltativo)",
                                                                                     width="large"),
                                            "Quote": st.column_config.NumberColumn("Quote", format="localized",
                                                                                   step=0.000001),
                                            "Valore quota": st.column_config.NumberColumn(
                                                "Valore quota", format="localized", step=0.000001),
                                            "Valuta quota": st.column_config.SelectboxColumn(
                                                "Val. quota", options=VALUTE, width="small"),
                                            "Importo": st.column_config.NumberColumn("Importo", format="localized", step=0.01),
                                            "Valuta": st.column_config.SelectboxColumn("Valuta", options=VALUTE,
                                                                                       default="EUR", width="small"),
                                            "Riscatto": st.column_config.NumberColumn("Riscatto", format="localized",
                                                                                      step=0.01)})
    tabella = tabella.copy()
    for i, r in tabella.iterrows():   # importo dalle quote, se coerente
        q, pz = _f(r["Quote"]), _f(r["Valore quota"])
        if q and pz and (r["Valuta quota"] or r["Valuta"] or "EUR") == (r["Valuta"] or "EUR"):
            tabella.at[i, "Importo"] = round(q * pz, 2)
    tabella["Valuta"] = tabella["Valuta"].fillna("EUR")
    cambi_manuali, totale = {}, 0.0
    for valuta in sorted(set(tabella["Valuta"]) - {"EUR"}):
        cambio, giorno = tasso(valuta)
        if cambio:
            st.caption(f"💱 Cambio BCE del {pd.to_datetime(giorno):%d/%m/%Y}: 1 € = "
                       f"{cambio:,.2f} {valuta}".replace(",", "X").replace(".", ",").replace("X", "."))
        else:
            cambi_manuali[valuta] = st.number_input(
                f"Cambio non disponibile in questo momento: quanti {valuta} per 1 €?", min_value=0.0,
                format="%.4f", key=f"pp_cambio_{valuta}_{v}") or None
    importi = pd.to_numeric(tabella["Importo"], errors="coerce").fillna(0)
    riscatti = pd.to_numeric(tabella["Riscatto"], errors="coerce")
    for imp, risc, valuta in zip(importi, riscatti, tabella["Valuta"]):
        cambio = 1.0 if valuta == "EUR" else (cambi_manuali.get(valuta) or tasso(valuta)[0])
        valore = min(imp, risc) if risc and not pd.isna(risc) else imp
        totale += valore / cambio if cambio else 0
    msg = f"Totale in euro: **{_euro(totale)}**"
    if letto and letto["totale_banca"]:
        diff = totale - letto["totale_banca"]
        msg += (" · ✅ coincide con il *Patrimonio totale* indicato da Fineco" if abs(diff) < 1
                else f" · ⚠️ Fineco indica {_euro(letto['totale_banca'])} (differenza {_euro(diff)})")
    st.markdown(msg)
    if st.button("💾 Salva i valori", type="primary", key=f"pp_salva_{v}", disabled=not nome):
        voci = [(r["Tipo"], r["Dettaglio"] if isinstance(r["Dettaglio"], str) else None, r["Importo"], r["Valuta"],
                 {"quote": r["Quote"], "prezzo": r["Valore quota"], "valuta_prezzo": r["Valuta quota"],
                  "riscatto": r["Riscatto"]})
                for _, r in tabella.iterrows() if r["Tipo"] and not pd.isna(r["Importo"])]
        try:
            salva_fotografia(nome, data_val, voci, f"file {letto['istituto']}" if letto else "manuale",
                             cambi_manuali)
            if letto and letto.get("posizioni") is not None:      # stessi file → costo e guadagno per prodotto
                from modules import _pat_posizioni as posizioni
                posizioni.salva(letto["posizioni"], data_val)
        except ValueError as e:
            st.error(str(e))
            return
        st.session_state.setdefault("_pat_flash", []).append(
            (f"Patrimonio {nome} al {data_val:%d/%m/%Y} salvato: {_euro(totale)}", "🏦"))
        st.session_state["pp_v"] = v + 1
        st.rerun()


def _storico() -> None:
    righe = db.leggi("""SELECT i.nome AS Istituto, v.data AS Data, SUM(v.valore) AS Totale, v.istituto_id, v.origine
                        FROM pat_valori v JOIN pat_istituti i ON i.id=v.istituto_id
                        GROUP BY v.istituto_id, v.data ORDER BY v.data DESC, i.nome""")
    if not righe:
        return
    with st.expander(f"🗂️ Aggiornamenti registrati ({len(righe)})"):
        for r in righe:
            c = st.columns([2, 1.2, 1.5, 1.2, 0.6])
            c[0].write(r["Istituto"])
            c[1].write(pd.to_datetime(r["Data"]).strftime("%d/%m/%Y"))
            c[2].write(_euro(r["Totale"]))
            c[3].caption(r["origine"] or "")
            if c[4].button("🗑️", key=f"pp_del_{r['istituto_id']}_{r['Data']}", help="Elimina questo aggiornamento"):
                db.esegui("DELETE FROM pat_valori WHERE istituto_id=? AND data=?", (r["istituto_id"], r["Data"]))
                st.rerun()


# --------------------------------------------------------------------------
# Patrimonio a fine anno
# --------------------------------------------------------------------------
def _fine_anno_app() -> pd.DataFrame:
    """Per ogni anno concluso (o appena concluso) e ogni istituto: la fotografia più vicina al 31/12, presa
    tra ottobre e il 10 gennaio dopo (le fotografie di fine anno si caricano spesso nei primi giorni)."""
    df = valori_df()
    if df.empty:
        return pd.DataFrame(columns=["anno", "data", "istituto", "voce", "valore"])
    oggi = date.today()
    righe = []
    for anno in range(df["data"].dt.year.min(), oggi.year + 1):
        if oggi < date(anno, 12, 28):
            continue
        da, a = pd.Timestamp(anno, 10, 1), pd.Timestamp(anno + 1, 1, 10)
        x = df[(df["data"] >= da) & (df["data"] <= a)]
        if x.empty:
            continue
        ultime = x.groupby("istituto")["data"].max()
        x = x[x["data"] == x["istituto"].map(ultime)]
        g = x.groupby(["istituto", "data", "voce"])["valore"].sum().reset_index()
        g["anno"] = anno
        righe.append(g)
    return pd.concat(righe, ignore_index=True) if righe else \
        pd.DataFrame(columns=["anno", "data", "istituto", "voce", "valore"])


def fine_anno() -> pd.DataFrame:
    """Fotografie di fine anno: quelle dell'app e, per gli anni o le banche che l'app non ha, quelle del tuo
    Excel. -> anno, data, istituto, voce, valore, fonte."""
    app = _fine_anno_app().assign(fonte="app")
    xls = db.leggi_df("SELECT anno, data, istituto, voce, valore FROM pat_fine_anno")
    if not xls.empty:
        xls["data"] = pd.to_datetime(xls["data"])
        gia = set(zip(app["anno"], app["istituto"]))
        xls = xls[[(a, i) not in gia for a, i in zip(xls["anno"], xls["istituto"])]].assign(fonte="Excel")
        app = pd.concat([app, xls], ignore_index=True)
    return app


def _anno_di(d: date) -> int | None:
    """Anno di cui una data è la fine (entro 45 giorni dal 31/12), altrimenti None."""
    for anno in (d.year, d.year - 1):
        if abs((d - date(anno, 12, 31)).days) <= 45:
            return anno
    return None


def _importa_fine_anno() -> None:
    with st.expander("📜 Aggiungi gli anni passati dal tuo Excel"):
        st.caption("Il tuo file *Patrimonio Totale* (una colonna per data): prendo le colonne di fine anno "
                   "(entro 45 giorni dal 31/12), comprese le banche che hai chiuso. Non cambiano il patrimonio di "
                   "oggi; per gli anni in cui l'app ha già le sue fotografie valgono quelle dell'app.")
        v = st.session_state.setdefault("pp_fa_v", 0)
        file = st.file_uploader("Excel del patrimonio", type=["xlsx", "xls"], key=f"pp_fa_{v}")
        if not file:
            return
        try:
            letto = leggi_excel_storico(file)
        except Exception as e:
            st.error(f"Non riesco a leggere il file: {e}")
            return
        righe = []
        for d, per_ist in letto["date"].items():
            anno = _anno_di(d)
            if anno is None:
                continue
            for ist, voci in per_ist.items():
                for voce in voci:
                    valore = voce[2] / letto["cambi"][d].get(voce[3], 1) if voce[3] != "EUR" else voce[2]
                    righe.append({"anno": anno, "data": d, "istituto": ist, "voce": voce[0], "valore": valore})
        if not righe:
            st.warning("Nel file non trovo colonne di fine anno.")
            return
        t = pd.DataFrame(righe)
        # se per un anno ci sono più colonne vicine al 31/12, tengo la più vicina
        t["dist"] = [abs((d - date(a, 12, 31)).days) for d, a in zip(t["data"], t["anno"])]
        migliore = t.groupby("anno")["dist"].min()
        t = t[t["dist"] == t["anno"].map(migliore)].drop(columns="dist")
        riep = t.groupby(["anno", "data"])["valore"].sum().reset_index()
        st.caption("Anni trovati: " + " · ".join(f"**{r.anno}** ({r.data:%d/%m/%Y}) {_euro0(r.valore)}"
                                                for r in riep.itertuples()))
        if st.button(f"⬆️ Salva {len(riep)} anni", type="primary", key=f"pp_fa_ok_{v}"):
            with db.connessione() as conn:
                conn.executemany("DELETE FROM pat_fine_anno WHERE anno=?", [(int(a),) for a in riep["anno"]])
                conn.executemany("INSERT INTO pat_fine_anno (anno, data, istituto, voce, valore) VALUES (?,?,?,?,?)",
                                 [(int(r.anno), r.data.isoformat(), r.istituto, r.voce, float(r.valore))
                                  for r in t.itertuples()])
            st.session_state["pp_fa_v"] = v + 1
            st.rerun()


def _tabella_fine_anno(righe: list[dict]) -> str:
    """Tabella anni in HTML, con la colonna del patrimonio totale in grassetto."""
    from html import escape

    def perc(x):
        return "" if x is None else f"{x:+.1%}".replace(".", ",")
    corpo = "".join(
        f"<tr><td class='fa-anno'>{r['Anno']}</td><td>{_euro0(r['Liquidità'])}</td><td>{_euro0(r['Investito'])}</td>"
        f"<td class='fa-tot'>{_euro0(r['Totale'])}</td>"
        f"<td>{'' if r['Variazione €'] is None else _euro0(r['Variazione €'])}</td>"
        f"<td>{perc(r['Variazione %'])}</td><td class='fa-txt'>{r['Rispetto al']}</td>"
        f"<td class='fa-txt fa-note'>{escape(r['Fotografie'])}</td></tr>" for r in righe)
    return f"""<style>
      .fa-wrap {{ overflow-x: auto; border: 1px solid rgba(49,51,63,.12); border-radius: .5rem; }}
      .fa {{ border-collapse: collapse; width: 100%; font-size: .875rem; font-family: "Source Sans Pro", sans-serif; }}
      .fa th, .fa td {{ padding: .45rem .7rem; border-bottom: 1px solid rgba(49,51,63,.08); text-align: right;
                        white-space: nowrap; font-variant-numeric: tabular-nums; }}
      .fa th {{ font-weight: 600; color: #444; background: #fafafa; }}
      .fa .fa-anno, .fa .fa-txt {{ text-align: left; }}
      .fa .fa-note {{ white-space: normal; color: #666; font-size: .8rem; min-width: 18rem; }}
      .fa .fa-tot {{ font-weight: 700; background: #faf4f6; }}
    </style>
    <div class="fa-wrap"><table class="fa"><thead><tr><th class="fa-anno">Anno</th><th>Liquidità</th>
    <th>Investito</th><th class="fa-tot">Totale</th><th>Variazione €</th><th>Variazione %</th>
    <th class="fa-txt">Rispetto al</th><th class="fa-txt">Fotografie</th></tr></thead>
    <tbody>{corpo}</tbody></table></div>"""


def _sezione_fine_anno() -> None:
    st.markdown("##### 📅 Patrimonio a fine anno")
    fa = fine_anno()
    if fa.empty:
        st.caption("Comparirà dopo la prima fotografia di fine anno.")
        _importa_fine_anno()
        return
    anni = sorted(fa["anno"].unique())
    # grafico: barre impilate per tipo, con il totale sopra
    per_voce = fa.groupby(["anno", "voce"])["valore"].sum().reset_index()
    per_voce["anno"] = per_voce["anno"].astype(str)
    tot = fa.groupby("anno")["valore"].sum()
    liq = fa[fa["voce"] == "Liquidità"].groupby("anno")["valore"].sum().reindex(anni).fillna(0)
    etich = pd.DataFrame({"anno": [str(a) for a in anni], "totale": [tot[a] for a in anni],
                          "testo": [f"{tot[a] / 1e6:.2f} M".replace(".", ",") if tot[a] >= 1e6
                                    else f"{tot[a] / 1e3:.0f} k" for a in anni]})
    barre = alt.Chart(per_voce).mark_bar().encode(
        x=alt.X("anno:N", title=None, axis=alt.Axis(labelAngle=0)),
        y=alt.Y("sum(valore):Q", title="€", axis=alt.Axis(format=",.0f")),
        color=alt.Color("voce:N", scale=alt.Scale(domain=VOCI, range=COLORI), legend=alt.Legend(title=None),
                        sort=VOCI),
        order=alt.Order("ordine:Q"),
        tooltip=[alt.Tooltip("anno:N", title="Anno"), alt.Tooltip("voce:N", title="Tipo"),
                 alt.Tooltip("valore:Q", title="€", format=",.0f")]
    ).transform_calculate(ordine=f"indexof({json.dumps(VOCI)}, datum.voce)")
    testi = alt.Chart(etich).mark_text(dy=-8, fontSize=12, fontWeight="bold", color="#1b2440").encode(
        x="anno:N", y="totale:Q", text="testo:N")
    st.altair_chart((barre + testi).properties(height=320), width="stretch")

    # tabella per anno
    righe, prec, anno_prec = [], None, None
    date_ = fa.groupby("anno").agg(dal=("data", "min"), al=("data", "max"))
    for a in anni:
        t, l = float(tot[a]), float(liq[a])
        vecchie = fa[(fa["anno"] == a) & (fa["data"] < pd.Timestamp(a, 12, 20))]
        note = ", ".join(f"{i} al {d:%d/%m}" for i, d in vecchie.groupby("istituto")["data"].max().items())
        righe.append({"Anno": str(a), "Liquidità": l, "Investito": t - l, "Totale": t,
                      "Variazione €": None if prec is None else t - prec,
                      "Variazione %": None if not prec else t / prec - 1,
                      "Rispetto al": "" if anno_prec is None else str(anno_prec),
                      "Fotografie": ("tutte al 31/12" if not note else "prima del 31/12: " + note)})
        prec, anno_prec = t, a
    euro = st.column_config.NumberColumn(format="euro")
    st.html(_tabella_fine_anno(righe[::-1]))

    # liquidità per banca
    with st.expander("💧 Liquidità di ogni banca a fine anno"):
        lb = fa[fa["voce"] == "Liquidità"].pivot_table(index="anno", columns="istituto", values="valore",
                                                          aggfunc="sum").reindex(anni)
        lb = lb.loc[:, lb.notna().any()].fillna(0)
        lb["Totale"] = lb.sum(axis=1)
        lb.index = lb.index.astype(str)
        st.dataframe(lb.iloc[::-1].reset_index().rename(columns={"anno": "Anno"}), hide_index=True, width="stretch",
                     column_config={c: euro for c in lb.columns})
        graf = alt.Chart(fa[fa["voce"] == "Liquidità"].assign(anno=lambda d: d["anno"].astype(str))).mark_bar().encode(
            x=alt.X("anno:N", title=None, axis=alt.Axis(labelAngle=0)),
            y=alt.Y("sum(valore):Q", title="Liquidità €", axis=alt.Axis(format=",.0f")),
            color=alt.Color("istituto:N", legend=alt.Legend(title=None)),
            tooltip=[alt.Tooltip("anno:N", title="Anno"), alt.Tooltip("istituto:N", title="Banca"),
                     alt.Tooltip("sum(valore):Q", title="€", format=",.0f")])
        st.altair_chart(graf.properties(height=260), width="stretch")
    mancano = [a for a in range(anni[0], anni[-1] + 1) if a not in anni]
    st.caption("Per gli anni in cui l'app ha le sue fotografie valgono quelle (polizze al valore di riscatto); per "
               "gli altri i valori del tuo Excel."
               + (f" Anni senza una fotografia di fine anno: {', '.join(map(str, mancano))}." if mancano else ""))
    _importa_fine_anno()


def sezione_patrimonio() -> None:
    with db.connessione() as conn:
        init_db(conn)
    df = valori_df()
    if df.empty:
        st.info("Nessun valore ancora registrato. Inizia caricando il file *Patrimonio totale* di Fineco qui sotto.")
    else:
        _riepilogo(df)
        st.divider()
        _sezione_fine_anno()
        st.divider()
    _aggiorna()
    _storico()
    _importa_storico()


# --------------------------------------------------------------------------
# Storico dal tuo Excel "Patrimonio Totale" (una colonna per data, un blocco per banca)
# --------------------------------------------------------------------------
def _nome_istituto_excel(testo: str) -> str:
    u = testo.upper()
    # il fondo pensione aderito tramite Mediobanca è il fondo Arti & Mestieri di Anima
    if "ANIMA" in u or "MESTIERI" in u or ("MEDIOBANCA" in u and "PENSION" in u):
        return ISTITUTO_ANIMA
    for chiave, nome in (("FINECO", "Fineco"), ("MEDIOBANCA", "Mediobanca Premier"), ("K&H", "K&H"),
                         ("GENERALI", "Generali"), ("MEDIOLANUM", "Mediolanum"), ("ALLIANZ", "Allianz"),
                         ("WISE", "Wise")):
        if chiave in u:
            return nome
    return testo.strip().title()


def _voce_excel(etichetta: str) -> tuple[str, str] | None:
    """(voce, valuta) della riga del tuo Excel, None se è un totale o una riga di servizio."""
    e = etichetta.lower()
    if e.startswith("totale") or "tasso" in e or "controvalore" in e:
        return None
    if "saldo" in e or "conto" in e:
        return "Liquidità", ("HUF" if "huf" in e else "EUR")
    if "obbligaz" in e:
        return "Obbligazioni", "EUR"
    if "azion" in e or "etf" in e or e.strip() == "certificati" or "dossier" in e:
        return "Azioni ed ETF", "EUR"
    if "fond" in e or "sicav" in e or "gestit" in e or "gestion" in e:
        return "Fondi e Sicav", "EUR"
    return "Altro", "EUR"


def leggi_excel_storico(file) -> dict:
    """Ritorna {data: {istituto: [voci]}} e i cambi usati. Il blocco 'Polizze / Previdenza' ha una riga per
    prodotto: l'istituto si ricava dal nome del prodotto."""
    grezzo = pd.read_excel(file, header=None, sheet_name=0)
    riga_date = max(range(min(len(grezzo), 10)),
                    key=lambda i: sum(isinstance(v, (datetime, pd.Timestamp)) for v in grezzo.iloc[i]))
    colonne = {j: pd.Timestamp(v).date() for j, v in enumerate(grezzo.iloc[riga_date])
               if isinstance(v, (datetime, pd.Timestamp))}
    if len(colonne) < 1:
        raise ValueError("Non trovo la riga con le date.")
    risultato: dict = {d: {} for d in colonne.values()}
    cambi: dict = {d: {} for d in colonne.values()}
    blocco, polizze = None, False
    totali_portafoglio: dict = {}
    con_dettaglio: set = set()      # (data, banca) con il portafoglio già diviso per tipo

    def numero(v):
        try:
            x = float(v)
        except (TypeError, ValueError):
            return None
        return None if pd.isna(x) else x

    for i in range(riga_date + 1, len(grezzo)):
        etichetta = grezzo.iat[i, 0]
        if not isinstance(etichetta, str) or not etichetta.strip():
            continue
        etichetta = etichetta.strip()
        valori = {d: numero(grezzo.iat[i, j]) for j, d in colonne.items()}
        if not any(valori.values()) and not etichetta.lower().startswith("totale"):
            if "POLIZZ" in etichetta.upper() or "PREVIDEN" in etichetta.upper():
                polizze, blocco = True, None          # inizia il blocco delle polizze
                continue
            tipo_riga = _voce_excel(etichetta)
            if polizze or tipo_riga is None or tipo_riga[0] != "Altro":
                continue                              # prodotto o voce vuoti (es. conto chiuso): si salta
            polizze, blocco = False, _nome_istituto_excel(etichetta)   # intestazione di una banca
            continue
        if polizze:
            if etichetta.lower().startswith("totale"):
                continue
            nota = grezzo.iat[i, max(colonne) + 1] if max(colonne) + 1 < grezzo.shape[1] else None
            dettaglio = etichetta + (f" {nota}" if isinstance(nota, str) else "")
            if _nome_istituto_excel(etichetta) == ISTITUTO_ANIMA:
                dettaglio = "Fondo pensione Arti & Mestieri"
            voce = ("Fondo pensione / TFR" if re.search(r"PREVID|PENSION|P-?PLAN|TAXBENEFIT|PIP", etichetta.upper())
                    else "Polizze")
            for d, v in valori.items():
                if v:
                    risultato[d].setdefault(_nome_istituto_excel(etichetta), []).append((voce, dettaglio, v, "EUR"))
            continue
        if blocco is None:
            continue
        if "tasso" in etichetta.lower():
            for d, v in valori.items():
                if v:
                    cambi[d]["HUF"] = v
            continue
        if etichetta.lower().startswith("totale portafoglio"):
            for d, v in valori.items():
                if v:
                    totali_portafoglio[(d, blocco)] = v
            continue
        tipo = _voce_excel(etichetta)
        if not tipo:
            continue
        for d, v in valori.items():
            if v:
                risultato[d].setdefault(blocco, []).append((tipo[0], f"{etichetta} (dal tuo Excel)", v, tipo[1]))
                if tipo[0] != "Liquidità":
                    con_dettaglio.add((d, blocco))
    # banche di cui il file dà solo il totale del portafoglio (es. Mediobanca): una voce unica
    for (d, ist), v in totali_portafoglio.items():
        if (d, ist) not in con_dettaglio:
            risultato[d].setdefault(ist, []).append(("Fondi e Sicav", "Portafoglio titoli (dal tuo Excel)", v, "EUR"))
    return {"date": risultato, "cambi": cambi}


def _importa_storico() -> None:
    with st.expander("📜 Importa valori passati dal tuo Excel (es. al 31/12/2025)"):
        st.caption("Il tuo file *Patrimonio Totale* con una colonna per data e un blocco per banca (Fineco, "
                   "Mediobanca, K&H…) più le polizze e i fondi pensione. Scegli le date da importare: diventano "
                   "fotografie del patrimonio a quella data. Servono per i confronti (es. la liquidità a inizio "
                   "anno) e non cambiano il patrimonio di oggi. Vengono importate solo le banche ancora presenti "
                   "nell'ultima data del file.")
        v = st.session_state.setdefault("pp_xs_v", 0)
        if st.session_state.get("pp_xs_msg"):
            st.info(st.session_state.pop("pp_xs_msg"))
        file = st.file_uploader("Excel del patrimonio", type=["xlsx", "xls"], key=f"pp_xs_{v}")
        if not file:
            return
        try:
            letto = leggi_excel_storico(file)
        except Exception as e:
            st.error(f"Non riesco a leggere il file: {e}")
            return
        date_ = sorted(letto["date"], reverse=True)
        attivi = set(letto["date"][date_[0]])
        scelte = st.multiselect("Date da importare", date_, default=date_[:1],
                                format_func=lambda d: d.strftime("%d/%m/%Y"), key=f"pp_xs_d_{v}")
        righe, originali = [], []
        for d in scelte:
            for ist, voci in letto["date"][d].items():
                if ist not in attivi:
                    continue
                for voce in voci:
                    valore = voce[2] / letto["cambi"][d].get(voce[3], 1) if voce[3] != "EUR" else voce[2]
                    righe.append({"Data": d.strftime("%d/%m/%Y"), "Istituto": ist, "Voce": voce[0],
                                  "Dettaglio": voce[1], "Valore €": round(valore, 2)})
                    originali.append((d, ist, voce))
        if not righe:
            return
        st.caption("Puoi correggere qui l'**istituto**, il **tipo** (es. un saldo che il file chiama «Certificati» ma è liquidità) "
                   "e il **valore** (es. il riscatto di una polizza al posto dei premi versati) prima di importare.")
        tab = st.data_editor(pd.DataFrame(righe), hide_index=True, width="stretch", key=f"pp_xs_tab_{v}",
                             disabled=["Data", "Dettaglio"],
                             column_config={"Voce": st.column_config.SelectboxColumn("Tipo", options=VOCI,
                                                                                     required=True),
                                            "Istituto": st.column_config.SelectboxColumn(
                                                "Istituto", required=True,
                                                options=sorted({i["nome"] for i in istituti()} |
                                                               {r["Istituto"] for r in righe})),
                                            "Valore €": st.column_config.NumberColumn("Valore €", format="localized",
                                                                                      step=0.01)})
        st.caption("Totale: " + " · ".join(f"{d} **{_euro(g['Valore €'].sum())}** (liquidità "
                                         f"{_euro(g[g['Voce'] == 'Liquidità']['Valore €'].sum())})"
                                         for d, g in tab.groupby("Data", sort=False)))
        if st.button(f"⬆️ Importa {len(tab)} valori", type="primary"):
            db.backup(f"prima_storico_patrimonio_{datetime.now():%Y%m%d_%H%M}.db")
            per_foto: dict = {}
            for (d, ist, voce), (_, r), orig in zip(originali, tab.iterrows(), righe):
                if abs(float(r["Valore €"] or 0) - orig["Valore €"]) > 0.005:   # corretto a mano: in euro
                    dett = re.sub(r"\s*\(premi versati\)", "", voce[1] or "")
                    voce = (voce[0], dett, float(r["Valore €"] or 0), "EUR")
                if r["Voce"] != orig["Voce"]:
                    voce = (r["Voce"],) + tuple(voce[1:])
                per_foto.setdefault((d, r["Istituto"] or ist), []).append(voce)
            # una nuova importazione sostituisce le precedenti dall'Excel per le stesse date (anche di istituti
            # letti male in passato); le fotografie da file della banca restano e hanno la precedenza
            for d in scelte:
                db.esegui("DELETE FROM pat_valori WHERE data=? AND origine='Excel storico'", (d.isoformat(),))
            saltati = []
            for (d, ist), voci in per_foto.items():
                proprie = db.leggi("""SELECT 1 FROM pat_valori v JOIN pat_istituti i ON i.id=v.istituto_id
                                      WHERE i.nome=? AND v.data=? LIMIT 1""", (ist, d.isoformat()))
                if proprie:
                    saltati.append(f"{ist} ({d:%d/%m/%Y})")
                    continue
                salva_fotografia(ist, d, voci, "Excel storico", cambi_manuali=letto["cambi"][d])
            db.esegui("""DELETE FROM pat_istituti WHERE id NOT IN (SELECT DISTINCT istituto_id FROM pat_valori)
                         AND nome IN ('Mediolanum', 'Allianz')""")
            if saltati:
                st.session_state["pp_xs_msg"] = ("Non ho sovrascritto i valori già caricati dai documenti della "
                                                 "banca per: " + ", ".join(saltati) + ".")
            st.session_state["pp_xs_v"] = v + 1
            st.success("Valori importati.")
            st.rerun()


def liquidita_al(giorno: date, tolleranza: int = 0) -> pd.DataFrame:
    """Liquidità di ogni istituto nella fotografia più recente fino a `giorno` (+ tolleranza in giorni)."""
    df = valori_df()
    if df.empty:
        return pd.DataFrame(columns=["istituto", "data", "liquidita", "investito"])
    limite = pd.Timestamp(giorno) + pd.Timedelta(days=tolleranza)
    x = df[df["data"] <= limite]
    if x.empty:
        return pd.DataFrame(columns=["istituto", "data", "liquidita", "investito"])
    ultime = x.groupby("istituto")["data"].max()
    x = x.join(ultime.rename("ultima"), on="istituto")
    x = x[x["data"] == x["ultima"]]
    out = x.groupby("istituto").agg(data=("data", "max"),
                                    liquidita=("valore", lambda s: s[x.loc[s.index, "voce"] == "Liquidità"].sum()),
                                    investito=("valore", lambda s: s[x.loc[s.index, "voce"] != "Liquidità"].sum()))
    return out.reset_index()


def contesto_ai() -> str:
    try:
        df = valori_df()
    except Exception:
        return ""
    if df.empty:
        return ""
    u = ultima_fotografia(df)
    righe = [f"## Patrimonio totale: {_euro(u['valore'].sum())}"]
    for (ist, data_v), g in u.groupby(["istituto", "data"]):
        righe.append(f"{ist} (al {data_v:%d/%m/%Y}): {_euro(g['valore'].sum())} — "
                     + ", ".join(f"{k} {_euro(x)}" for k, x in g.groupby('voce')['valore'].sum().items()))
    return "\n".join(righe)
