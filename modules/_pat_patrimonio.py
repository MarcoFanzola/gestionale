"""Patrimonio per istituto: valori per tipo (liquidità, fondi, azioni…) aggiornati a una data.

Ogni aggiornamento di un istituto è una "fotografia" (stessa data, più voci). Il patrimonio
totale somma, per ogni istituto, la fotografia più recente.
"""
from __future__ import annotations

import json
import re
import urllib.request
import xml.etree.ElementTree as ET
from datetime import date, datetime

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
"""


def init_db(conn):
    conn.executescript(SCHEMA)
    colonne = {r[1] for r in conn.execute("PRAGMA table_info(pat_valori)")}
    for nome, tipo in (("valuta", "TEXT DEFAULT 'EUR'"), ("importo_valuta", "REAL"), ("cambio", "REAL")):
        if nome not in colonne:
            conn.execute(f"ALTER TABLE pat_valori ADD COLUMN {nome} {tipo}")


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
            voci.append(("Polizze", "Polizze assicurative", valore or 0))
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
        voci.append((voce, f"{desc} · {isin}" + (f" · {var}%" if var else ""), _numero_it(r["CTV in Euro"])))
    voci.insert(0, ("Liquidità", "Conto corrente (saldo)", 0.0))
    return {"data": date.today(), "voci": voci, "totale_banca": None, "istituto": "Mediobanca Premier",
            "avviso": "Il file contiene solo i titoli: inserisci a mano il saldo del conto corrente nella riga "
                      "Liquidità."}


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
                    voci.append(("Fondi e Sicav", f"{nomi.get(m[1], m[1])} · {m[1]}", _num(valore), valuta))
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
        voci.append(("Fondo pensione / TFR", f"{prodotto} (PIP n. {numero[1] if numero else '?'})",
                     _euro_it(m[1])))
    elif m := re.search(r"Valore di riscatto:\s*€ ?([\d.]+,\d{2})", t):
        nome = re.search(r"Riepilogo della polizza vita (.+?)\s+n° ?(\d+)", re.sub(r"\s+", " ", t))
        quando = re.search(r"alla data del (\d{2})/(\d{2})/(\d{4})", t)
        if quando:
            giorno = date(int(quando[3]), int(quando[2]), int(quando[1]))
        premi = re.search(r"Totale premi versati:\s*€ ?([\d.]+,\d{2})", t)
        dettaglio = (f"{nome[1].strip()} (n. {nome[2]})" if nome else "Polizza vita") + \
            (f" · premi versati {premi[1]} €" if premi else "")
        voci.append(("Polizze", dettaglio, _euro_it(m[1])))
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
    codice = re.search(r"Codice di iscrizione: ?(\d+)", testo)
    dettaglio = "Arti & Mestieri" + (f" · comparto {comparto[1].strip().title()}" if comparto else "") + \
        (f" (iscrizione n. {codice[1]})" if codice else "")
    return {"data": date(int(a), int(mm), int(g)), "voci": [("Fondo pensione / TFR", dettaglio, _euro_it(valore))],
            "totale_banca": None, "istituto": ISTITUTO_ANIMA,
            "avviso": "Il prospetto è annuale: durante l'anno puoi aggiornare il valore a mano con la posizione "
                      "che vedi sul sito del fondo (scegli questo istituto, la tabella si compila con i valori "
                      "precedenti e cambi solo l'importo)."}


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
        dati = leggi_mediobanca_titoli(file, nome_file)
    else:
        dati = leggi_fineco(file, nome_file)
        dati["istituto"] = "Fineco"
    dati["voci"] = [tuple(v) + ("EUR",) if len(v) == 3 else tuple(v) for v in dati["voci"]]
    return dati


def leggi_files_patrimonio(files) -> dict:
    """Più file dello stesso istituto (es. K&H: conto EUR + conto HUF + titoli) diventano un solo aggiornamento."""
    letti = [leggi_file_patrimonio(f, f.name) for f in files]
    istituti_letti = {x["istituto"] for x in letti}
    if len(istituti_letti) > 1:
        raise ValueError("I file sono di istituti diversi (" + ", ".join(sorted(istituti_letti)) +
                         "): caricali uno alla volta.")
    unito = {"data": max(x["data"] for x in letti), "voci": [v for x in letti for v in x["voci"]],
             "totale_banca": letti[0]["totale_banca"] if len(letti) == 1 else None,
             "istituto": letti[0]["istituto"],
             "avviso": " ".join(x["avviso"] for x in letti if x.get("avviso")) or None}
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


def salva_fotografia(istituto: str, data_val: date, voci: list[tuple], origine: str,
                     cambi_manuali: dict | None = None) -> None:
    """voci = (tipo, dettaglio, importo, valuta); gli importi in valuta sono convertiti al cambio BCE."""
    righe = []
    for tipo, dett, importo, valuta in voci:
        if not importo:
            continue
        valuta = valuta or "EUR"
        cambio = (cambi_manuali or {}).get(valuta) or tasso(valuta)[0]
        if not cambio:
            raise ValueError(f"Manca il cambio EUR/{valuta}.")
        righe.append((tipo, dett or None, round(float(importo) / cambio, 2), valuta, float(importo),
                      None if valuta == "EUR" else cambio))
    with db.connessione() as conn:
        conn.execute("INSERT OR IGNORE INTO pat_istituti (nome) VALUES (?)", (istituto.strip(),))
        iid = conn.execute("SELECT id FROM pat_istituti WHERE nome=?", (istituto.strip(),)).fetchone()[0]
        conn.execute("DELETE FROM pat_valori WHERE istituto_id=? AND data=?", (iid, data_val.isoformat()))
        conn.executemany("""INSERT INTO pat_valori (istituto_id, data, voce, dettaglio, valore, valuta,
                            importo_valuta, cambio, origine) VALUES (?,?,?,?,?,?,?,?,?)""",
                         [(iid, data_val.isoformat(), *r, origine) for r in righe])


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
    tab.columns = [f"{k} · {date_agg[k]}" if k in date_agg else k for k in tab.columns]
    tab = tab.reset_index().rename(columns={"voce": "Tipo"})
    numeriche = [k for k in tab.columns if k != "Tipo"]
    tab[numeriche] = tab[numeriche].map(_euro0)
    st.dataframe(tab.style
                 .apply(lambda r: ["font-weight:700" if r["Tipo"] == "TOTALE" else "" for _ in r], axis=1),
                 hide_index=True, width="stretch")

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

    with st.expander("🔍 Dettaglio delle voci"):
        d = u[["istituto", "voce", "dettaglio", "valore", "valuta", "importo_valuta"]].sort_values(
            ["istituto", "voce"]).copy()
        d["In valuta"] = d.apply(lambda r: "" if (r["valuta"] or "EUR") == "EUR" else
                                 f"{r['importo_valuta']:,.0f} {r['valuta']}".replace(",", "."), axis=1)
        d = d.drop(columns=["valuta", "importo_valuta"])
        d.columns = ["Istituto", "Tipo", "Dettaglio", "Valore €", "In valuta"]
        d["Valore €"] = d["Valore €"].map(_euro)
        st.dataframe(d, hide_index=True, width="stretch")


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
               "(.xls); **Mediobanca Premier** → *I miei titoli* (.csv); **K&H** → estratti PDF del conto in euro, "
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
            if letto.get("avviso"):
                st.info(letto["avviso"])
        except Exception as e:
            st.error(f"Non riesco a leggere i file: {e}")
    data_val = c2.date_input("Valori al", value=letto["data"] if letto else date.today(), format="DD/MM/YYYY",
                             key=f"pp_data_{v}_{letto['data'] if letto else ''}")

    colonne = ["Tipo", "Dettaglio", "Importo", "Valuta"]
    if letto:
        base = pd.DataFrame(letto["voci"], columns=colonne)
    else:
        prec = db.leggi("""SELECT v.voce, v.dettaglio, COALESCE(v.importo_valuta, v.valore) AS imp,
                                  COALESCE(v.valuta, 'EUR') AS val
                           FROM pat_valori v JOIN pat_istituti i ON i.id=v.istituto_id
                           WHERE i.nome=? AND v.data=(SELECT MAX(data) FROM pat_valori WHERE istituto_id=i.id)""",
                        (nome,))
        base = pd.DataFrame([(p["voce"], p["dettaglio"], p["imp"], p["val"]) for p in prec]
                            or [("Liquidità", "", 0.0, "EUR")], columns=colonne)
    tabella = st.data_editor(base, num_rows="dynamic", hide_index=True, width="stretch",
                             key=f"pp_tab_{v}_{nome}_{len(files or [])}",
                             column_config={"Tipo": st.column_config.SelectboxColumn("Tipo", options=VOCI,
                                                                                     required=True),
                                            "Dettaglio": st.column_config.TextColumn("Dettaglio (facoltativo)"),
                                            "Importo": st.column_config.NumberColumn("Importo", format="localized", step=0.01),
                                            "Valuta": st.column_config.SelectboxColumn("Valuta", options=VALUTE,
                                                                                       default="EUR", width="small")})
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
    for imp, valuta in zip(importi, tabella["Valuta"]):
        cambio = 1.0 if valuta == "EUR" else (cambi_manuali.get(valuta) or tasso(valuta)[0])
        totale += imp / cambio if cambio else 0
    msg = f"Totale in euro: **{_euro(totale)}**"
    if letto and letto["totale_banca"]:
        diff = totale - letto["totale_banca"]
        msg += (" · ✅ coincide con il *Patrimonio totale* indicato da Fineco" if abs(diff) < 1
                else f" · ⚠️ Fineco indica {_euro(letto['totale_banca'])} (differenza {_euro(diff)})")
    st.markdown(msg)
    if st.button("💾 Salva i valori", type="primary", key=f"pp_salva_{v}", disabled=not nome):
        voci = [(r["Tipo"], r["Dettaglio"] if isinstance(r["Dettaglio"], str) else None, r["Importo"], r["Valuta"])
                for _, r in tabella.iterrows() if r["Tipo"] and not pd.isna(r["Importo"])]
        try:
            salva_fotografia(nome, data_val, voci, f"file {letto['istituto']}" if letto else "manuale",
                             cambi_manuali)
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


def sezione_patrimonio() -> None:
    with db.connessione() as conn:
        init_db(conn)
    df = valori_df()
    if df.empty:
        st.info("Nessun valore ancora registrato. Inizia caricando il file *Patrimonio totale* di Fineco qui sotto.")
    else:
        _riepilogo(df)
        st.divider()
    _aggiorna()
    _storico()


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
