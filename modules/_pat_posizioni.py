"""Dettaglio per prodotto: le posizioni (titoli, fondi, ETF, certificati…) con costo di carico e valore di mercato,
come le danno le banche. Serve a vedere il guadagno o la perdita di ogni prodotto dall'acquisto; le fotografie
salvate restano anche per gli anni seguenti (rendimento nell'anno per prodotto)."""
from __future__ import annotations

import re
from collections import Counter
from datetime import date

import altair as alt
import pandas as pd
import streamlit as st

import database as db
from modules import _pat_patrimonio as patrimonio

SCHEMA = """
CREATE TABLE IF NOT EXISTS pat_posizioni (
    id             INTEGER PRIMARY KEY AUTOINCREMENT,
    istituto       TEXT NOT NULL,
    data           TEXT NOT NULL,
    prodotto       TEXT NOT NULL,
    isin           TEXT,
    tipo           TEXT,
    quantita       REAL,
    valuta         TEXT,
    valore_carico  REAL,
    valore_mercato REAL,
    origine        TEXT,
    creato         TEXT DEFAULT (datetime('now','localtime'))
);
CREATE INDEX IF NOT EXISTS ix_pat_posizioni ON pat_posizioni (istituto, data);
-- costo (quanto hai versato) dei prodotti per cui le banche non danno il prezzo di carico: polizze, fondi pensione…
CREATE TABLE IF NOT EXISTS pat_costi (
    istituto TEXT NOT NULL,
    chiave   TEXT NOT NULL,
    costo    REAL,
    PRIMARY KEY (istituto, chiave)
);
"""

TIPI_FINECO = {"Azione": "Azione", "ETF": "ETF", "Fondo": "Fondo", "Fondo PAC": "Fondo (PAC)",
               "Obbligazione": "Obbligazione", "Certificato": "Certificato"}


def init_db(conn) -> None:
    conn.executescript(SCHEMA)
    init_costi(conn)


def _num_it(v) -> float | None:
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def _num(v) -> float | None:
    try:
        x = float(v)
    except (TypeError, ValueError):
        return _num_it(v)
    return None if pd.isna(x) else x


def leggi_fineco_portafoglio(file) -> pd.DataFrame:
    """Export «Portafoglio di sintesi» di Fineco (portafoglio-export.xls)."""
    grezzo = pd.read_excel(file, header=None)
    riga = next(i for i in range(min(10, len(grezzo))) if str(grezzo.iat[i, 0]).strip() == "Titolo")
    file.seek(0)
    d = pd.read_excel(file, header=riga)
    d.columns = [str(c).strip() for c in d.columns]
    d = d[d["ISIN"].notna() & d["Titolo"].notna()]
    out = pd.DataFrame({
        "prodotto": d["Titolo"].astype(str).str.strip(), "isin": d["ISIN"].astype(str).str.strip(),
        "tipo": d["Strumento"].astype(str).map(lambda t: TIPI_FINECO.get(t.strip(), t.strip())),
        "quantita": d["Quantità"].map(_num), "valuta": d["Valuta"].astype(str).str.strip(),
        "prezzo": d["P.zo di mercato"].map(_num) if "P.zo di mercato" in d.columns else None,
        "valore_carico": d["Valore di carico"].map(_num),
        # obbligazioni: Fineco conta nel patrimonio anche il rateo (interessi maturati della cedola in corso)
        "valore_mercato": d["Valore di mercato €"].map(_num).fillna(0)
        + (d["Rateo"].map(_num).fillna(0) if "Rateo" in d.columns else 0)})
    out["istituto"] = "Fineco"
    return out


def leggi_fineco_reporting(file) -> pd.DataFrame:
    """Export «financial-reporting» di Fineco (dossier in consulenza Advice), foglio «Posizioni Aperte»: niente ISIN
    né prezzo di carico, ma valore attuale e P&L; il costo è valore − P&L."""
    d = pd.read_excel(file, sheet_name="Posizioni Aperte")
    d.columns = [str(c).strip() for c in d.columns]
    d = d[d["Nome"].notna()]
    valore = d["Valore attuale €"].map(_num)
    pl = d["P&L €"].map(_num).fillna(0)
    tipi = {"fondi e sicav": "Fondo", "etf": "ETF", "azioni": "Azione", "obbligazioni": "Obbligazione"}
    out = pd.DataFrame({
        "prodotto": d["Nome"].astype(str).str.strip(), "isin": None,
        "tipo": d["Tipo"].astype(str).str.strip().str.lower().map(lambda t: tipi.get(t, t.capitalize())),
        "quantita": None, "valuta": d["Divisa"].astype(str).str.strip(),
        "valore_carico": (valore - pl).round(2), "valore_mercato": valore})
    out["istituto"] = "Fineco"
    return out


def leggi_mediobanca_posizioni(file) -> pd.DataFrame:
    """File «I miei titoli» (.csv) di Mediobanca Premier: il costo è il controvalore meno l'utile/perdita."""
    d = pd.read_csv(file, sep=";", dtype=str, encoding_errors="replace")
    d.columns = [c.strip() for c in d.columns]
    d = d.dropna(subset=["ISIN"])
    valore = d["CTV in Euro"].map(_num_it)
    utile = d["Utile/Perdita"].map(_num_it).fillna(0)
    out = pd.DataFrame({
        "prodotto": d["Descrizione Titolo"].astype(str).str.strip(), "isin": d["ISIN"].astype(str).str.strip(),
        "tipo": d["Descrizione Titolo"].astype(str).str.upper().map(
            lambda t: "Certificato" if t.startswith(("BSKT", "CERT")) else "Fondo"),
        "quantita": d["Q.tà"].map(_num_it), "valuta": d["Divisa"].astype(str).str.strip(),
        "valore_carico": (valore - utile).round(2), "valore_mercato": valore})
    out["istituto"] = "Mediobanca Premier"
    return out


def leggi_file(file) -> pd.DataFrame:
    nome = (getattr(file, "name", "") or "").lower()
    if nome.endswith(".csv"):
        return leggi_mediobanca_posizioni(file)
    try:
        fogli = pd.ExcelFile(file).sheet_names
        file.seek(0)
        if "Posizioni Aperte" in fogli:
            return leggi_fineco_reporting(file)
        return leggi_fineco_portafoglio(file)
    except StopIteration:
        raise ValueError("Non riconosco il file: servono l'export «Portafoglio» di Fineco (.xls) o «I miei "
                         "titoli» di Mediobanca (.csv).")


def salva(pos: pd.DataFrame, giorno: date) -> None:
    """Una fotografia per istituto e giorno: i file dello stesso istituto caricati insieme si sommano (es. i due
    dossier Fineco); un nuovo caricamento nello stesso giorno sostituisce il precedente."""
    with db.connessione() as conn:
        for ist in pos["istituto"].unique():
            conn.execute("DELETE FROM pat_posizioni WHERE istituto=? AND data=?", (ist, giorno.isoformat()))
        conn.executemany(
            "INSERT INTO pat_posizioni (istituto, data, prodotto, isin, tipo, quantita, valuta, valore_carico, "
            "valore_mercato, origine) VALUES (?,?,?,?,?,?,?,?,?,?)",
            [(r.istituto, giorno.isoformat(), r.prodotto, r.isin, r.tipo, r.quantita, r.valuta, r.valore_carico,
              r.valore_mercato, "file") for r in pos.itertuples()])


def ultime_posizioni() -> pd.DataFrame:
    righe = db.leggi("""SELECT p.* FROM pat_posizioni p JOIN (SELECT istituto, MAX(data) AS d FROM pat_posizioni
                        GROUP BY istituto) u ON u.istituto=p.istituto AND u.d=p.data""")
    return pd.DataFrame(righe)


def ultima_data() -> str | None:
    r = db.leggi("SELECT MAX(data) AS d FROM pat_posizioni")
    return r[0]["d"] if r else None


TIPI_VOCE = {"Polizze": "Polizza", "Fondo pensione / TFR": "Fondo pensione", "Fondi e Sicav": "Fondo",
             "Azioni ed ETF": "Azione / ETF", "Obbligazioni": "Obbligazione", "Altro": "Altro"}
_VERSATO = re.compile(r"(?:premi )?versat[oi]\s*([\d.]+,\d{2})", re.I)
GRUPPO_PREVIDENZA = ("Polizze", "Fondo pensione / TFR")


def init_costi(conn) -> None:
    colonne = {r[1] for r in conn.execute("PRAGMA table_info(pat_costi)")}
    if "data" not in colonne:
        conn.execute("ALTER TABLE pat_costi ADD COLUMN data TEXT")
    if "codice" not in colonne:
        conn.execute("ALTER TABLE pat_costi ADD COLUMN codice TEXT")


def _versato_da_documenti(v: pd.DataFrame) -> dict:
    """(istituto, chiave) -> (versato, data) dall'ultimo documento che lo riporta (riepiloghi Generali, prospetti
    del fondo pensione…), anche se l'ultima fotografia è stata inserita a mano."""
    x = v[v["dettaglio"].fillna("").map(lambda d: bool(_VERSATO.search(d)))].copy()
    if x.empty:
        return {}
    x["versato"] = x["dettaglio"].map(lambda d: _num_it(_VERSATO.search(d).group(1)))
    g = x.groupby(["istituto", "chiave", "data"], as_index=False)["versato"].sum().sort_values("data")
    return {(r.istituto, r.chiave): (float(r.versato), r.data.date()) for r in g.itertuples()}


def _flussi_dopo(ist: str, voce: str, codice: str | None, unico: bool, dopo: date, flussi: pd.DataFrame | None,
                 contributi: pd.DataFrame) -> float:
    """Versamenti nel prodotto successivi alla data del valore noto: contributi in busta paga, premi pagati,
    acquisti meno vendite. Senza codice si attribuiscono solo se il prodotto è l'unico del suo genere
    nell'istituto (es. l'unico fondo pensione)."""
    tot = 0.0
    previdenza = voce in GRUPPO_PREVIDENZA
    if previdenza and unico and not contributi.empty:
        c = contributi[(contributi["istituto"] == ist) & (contributi["data"] > pd.Timestamp(dopo))]
        tot += float(c["importo"].sum())
    if flussi is None or flussi.empty or not (codice or unico):
        return tot
    m = flussi[(flussi["ist"] == ist) & (flussi["data"] > pd.Timestamp(dopo))]
    if codice:
        m = m[m["descrizione"].fillna("").str.upper().str.contains(re.escape(codice.upper()))]
    if previdenza:
        tot += float(m[m["categoria"] == "Polizze vita e previdenza"]["importo"].sum())
    else:
        tot += float(m[m["tipo"] == "Investimento"]["importo"].sum())
        tot -= float(m[m["categoria"] == "Disinvestimenti"]["importo"].sum())
    return tot


def da_patrimonio(con_file: set, flussi: pd.DataFrame | None = None) -> pd.DataFrame:
    """Prodotti presi dalle fotografie del patrimonio (🏦 Patrimonio) per ciò che i file delle posizioni non
    coprono: le banche e compagnie senza file (Generali, K&H, Arti & Mestieri…) e, per tutte, polizze e fondi
    pensione. Un prodotto diviso in comparti diventa una riga sola.
    Costo = ultimo «versato» noto (dai documenti o scritto da te, il più recente) + i versamenti successivi che
    l'app conosce: così basta scriverlo una volta."""
    v = patrimonio.valori_df()
    if v.empty:
        return pd.DataFrame()
    v = v[v["voce"] != "Liquidità"].copy()
    v["chiave"] = [patrimonio._chiave_prodotto(d) or voce for d, voce in zip(v["dettaglio"], v["voce"])]
    documenti = _versato_da_documenti(v)
    ultime = v.groupby("istituto")["data"].transform("max")
    v = v[(v["data"] == ultime)]
    v = v[~v["istituto"].isin(con_file) | v["voce"].isin(GRUPPO_PREVIDENZA)].copy()
    if v.empty:
        return pd.DataFrame()
    v["nome"] = v["dettaglio"].fillna(v["voce"]).astype(str).str.split(" · ").str[0] \
        .str.replace(r"\s*\(dal tuo Excel\)", "", regex=True).str.strip()
    g = v.groupby(["istituto", "chiave"], as_index=False).agg(
        prodotto=("nome", "first"), voce=("voce", "first"), data=("data", "max"), valore_mercato=("valore", "sum"))
    g["gruppo"] = g["voce"].isin(GRUPPO_PREVIDENZA)
    quanti = g.groupby(["istituto", "gruppo"])["chiave"].transform("size")
    manuali = {(r["istituto"], r["chiave"]): r for r in db.leggi("SELECT * FROM pat_costi")}
    contributi = pd.DataFrame(db.leggi("SELECT istituto, data, importo FROM pat_contributi")) \
        if db.leggi("SELECT name FROM sqlite_master WHERE name='pat_contributi'") else pd.DataFrame()
    if not contributi.empty:
        contributi["data"] = pd.to_datetime(contributi["data"])
    basi, costi, codici = [], [], []
    for r, n in zip(g.itertuples(), quanti):
        k = (r.istituto, r.chiave)
        candidati = []
        if k in documenti:
            candidati.append((documenti[k][1], documenti[k][0], "documento"))
        if k in manuali and manuali[k]["costo"] is not None:
            m = manuali[k]
            candidati.append((pd.to_datetime(m["data"]).date() if m["data"] else date.today(), m["costo"],
                              "a mano"))
        codice = manuali[k]["codice"] if k in manuali else None
        codici.append(codice)
        if not candidati:
            basi.append(None)
            costi.append(None)
            continue
        quando, base, fonte = max(candidati, key=lambda c: c[0])
        basi.append((base, quando, fonte))
        costi.append(base + _flussi_dopo(r.istituto, r.voce, codice, n == 1, quando, flussi, contributi))
    g["valore_carico"] = costi
    g["base"] = basi
    g["codice"] = codici
    g["tipo"] = g["voce"].map(lambda x: TIPI_VOCE.get(x, x))
    g["isin"] = None
    g["data"] = g["data"].dt.strftime("%Y-%m-%d")
    return g[["istituto", "chiave", "prodotto", "isin", "tipo", "data", "valore_carico", "valore_mercato", "base",
              "codice"]]


def _costi_manuali(altri: pd.DataFrame) -> None:
    if altri.empty:
        return
    mancano = int(altri["valore_carico"].isna().sum())
    with st.expander("✏️ Quanto hai versato nei prodotti senza prezzo di carico (polizze, fondi pensione, K&H…)"
                     + (f" · ⚠️ {mancano} da completare" if mancano else " · ✅ completo"), expanded=bool(mancano)):
        st.caption("Le banche non danno il costo di questi prodotti. **Basta scriverlo una volta**: da quella data "
                   "l'app aggiunge da sola i versamenti successivi che conosce (TFR e contributi caricati da Anima, "
                   "premi pagati dal conto, acquisti e vendite). Per le polizze e il fondo pensione Generali il "
                   "versato si legge già dai documenti, e si aggiorna ogni volta che li carichi. "
                   "**Riconosci versamenti**: serve solo se in un istituto ci sono più prodotti dello stesso tipo "
                   "(es. due fondi K&H): scrivi una parola che compare nella descrizione dei relativi movimenti "
                   "(es. il numero di polizza o il nome del fondo).")
        tab = pd.DataFrame({
            "Istituto": altri["istituto"], "chiave": altri["chiave"], "Prodotto": altri["prodotto"],
            "Valore oggi": altri["valore_mercato"],
            "Versato in tutto": [b[0] if b else None for b in altri["base"]],
            "Al": [f"{b[1]:%d/%m/%Y} ({b[2]})" if b else "" for b in altri["base"]],
            "Costo oggi": altri["valore_carico"],
            "Riconosci versamenti": altri["codice"].fillna("")})
        ed = st.data_editor(tab, hide_index=True, width="stretch", key="ppos_costi",
                            column_order=["Istituto", "Prodotto", "Valore oggi", "Versato in tutto", "Al",
                                          "Costo oggi", "Riconosci versamenti"],
                            disabled=["Istituto", "Prodotto", "Valore oggi", "Al", "Costo oggi"],
                            column_config={"Valore oggi": st.column_config.NumberColumn(format="euro"),
                                           "Versato in tutto": st.column_config.NumberColumn(
                                               format="euro", min_value=0,
                                               help="Totale versato fino a oggi (o fino alla data del documento)"),
                                           "Costo oggi": st.column_config.NumberColumn(
                                               format="euro", help="Versato + versamenti successivi registrati")})
        if st.button("💾 Salva i versamenti", key="ppos_costi_ok"):
            oggi = date.today().isoformat()
            with db.connessione() as conn:
                for (_, r), (_, o) in zip(ed.iterrows(), tab.iterrows()):
                    nuovo, vecchio = r["Versato in tutto"], o["Versato in tutto"]
                    cambiato = not ((pd.isna(nuovo) and pd.isna(vecchio)) or
                                    (not pd.isna(nuovo) and not pd.isna(vecchio) and abs(nuovo - vecchio) < 0.005))
                    codice = (r["Riconosci versamenti"] or "").strip() or None
                    gia = conn.execute("SELECT costo, data FROM pat_costi WHERE istituto=? AND chiave=?",
                                       (r["Istituto"], r["chiave"])).fetchone()
                    if cambiato:
                        if pd.isna(nuovo):
                            conn.execute("DELETE FROM pat_costi WHERE istituto=? AND chiave=?",
                                         (r["Istituto"], r["chiave"]))
                            continue
                        conn.execute("INSERT OR REPLACE INTO pat_costi (istituto, chiave, costo, data, codice) "
                                     "VALUES (?,?,?,?,?)", (r["Istituto"], r["chiave"], float(nuovo), oggi, codice))
                    elif codice != (o["Riconosci versamenti"] or None):
                        if gia:
                            conn.execute("UPDATE pat_costi SET codice=? WHERE istituto=? AND chiave=?",
                                         (codice, r["Istituto"], r["chiave"]))
                        else:
                            conn.execute("INSERT INTO pat_costi (istituto, chiave, costo, data, codice) "
                                         "VALUES (?,?,NULL,NULL,?)", (r["Istituto"], r["chiave"], codice))
            st.rerun()


def _euro(x) -> str:
    if x is None or pd.isna(x):
        return ""
    return f"€ {x:,.0f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _carica() -> None:
    v = st.session_state.setdefault("ppos_v", 0)
    files = st.file_uploader("Fineco: export Portafoglio (.xls) e, per il dossier Advice, «financial-reporting» (.xls); "
                             "Mediobanca: «I miei titoli» (.csv)",
                             type=["xls", "xlsx", "csv"], accept_multiple_files=True, key=f"ppos_f_{v}")
    if not files:
        return
    letti = []
    for f in files:
        try:
            letti.append(leggi_file(f))
        except Exception as e:
            st.error(f"{f.name}: {e}")
    if not letti:
        return
    pos = pd.concat(letti, ignore_index=True)
    riep = pos.groupby("istituto").agg(n=("prodotto", "size"), valore=("valore_mercato", "sum"))
    st.success(" · ".join(f"**{i}**: {int(r.n)} prodotti, {_euro(r.valore)}" for i, r in riep.iterrows()))
    if pos["istituto"].eq("Fineco").any() and sum(1 for f in files if not f.name.lower().endswith(".csv")) == 1:
        st.info("Hai caricato un solo file Fineco: se hai due dossier, caricali **insieme**, altrimenti il secondo "
                "sostituisce il primo.")
    doppi = int(pos[pos["isin"].notna()].duplicated(subset=["istituto", "isin", "quantita", "valore_mercato"]).sum())
    if doppi > 5:
        st.warning(f"{doppi} posizioni compaiono due volte: forse hai caricato due volte lo stesso file.")
    if st.button("💾 Salva le posizioni di oggi", type="primary", key=f"ppos_ok_{v}"):
        salva(pos, date.today())
        st.session_state["ppos_v"] = v + 1
        st.rerun()


def sezione_dettaglio(flussi: pd.DataFrame | None = None) -> None:
    """Sottosezione con due viste: guadagno dall'acquisto e guadagno nell'anno (Livello 2)."""
    from modules import _pat_rendimenti as rendimenti
    DALL, ANNO = "🌱 Dall'acquisto", "📅 Nell'anno"
    vista = st.segmented_control("Vista", [DALL, ANNO], default=DALL, key="ppos_vista",
                                 label_visibility="collapsed") or DALL
    if vista == ANNO:
        pos = ultime_posizioni()
        mb = pos[pos["istituto"] == rendimenti.MEDIOBANCA] if not pos.empty else None
        rendimenti.sezione(mb)
        return
    _dall_acquisto(flussi)


def _dall_acquisto(flussi: pd.DataFrame | None = None) -> None:
    """Guadagno o perdita di ogni prodotto rispetto al prezzo di carico."""
    st.caption("Per ogni titolo, fondo, ETF o certificato: **quanto hai pagato** (prezzo medio di carico, compresi "
               "tutti i versamenti dei piani di accumulo) e **quanto vale oggi**, come li calcolano le banche. È il "
               "guadagno dall'acquisto, non solo di quest'anno: quello dell'anno è nella vista 📅 Nell'anno.")
    st.caption("📥 Le posizioni si aggiornano da sole quando aggiorni in 🏦 Patrimonio **Fineco** (Patrimonio totale + "
               "Portafoglio + financial-reporting, insieme) e **Mediobanca Premier** (I miei titoli).")
    pos = ultime_posizioni()
    altri = da_patrimonio(set(pos["istituto"]) if not pos.empty else set(), flussi)
    if not pos.empty:
        pos["chiave"] = pos["isin"].where(pos["isin"].notna() & (pos["isin"].astype(str).str.len() > 5),
                                          pos["prodotto"])
    pos = pd.concat([d for d in (pos, altri) if not d.empty], ignore_index=True) if not (pos.empty and altri.empty) \
        else pd.DataFrame()
    if pos.empty:
        st.info("Carica l'export del portafoglio Fineco e «I miei titoli» Mediobanca per vedere il dettaglio.")
        return
    _costi_manuali(altri)
    istituti = sorted(pos["istituto"].unique())
    breve = lambda n: "Arti & Mestieri" if "Arti & Mestieri" in n else n
    # pulsanti a scelta multipla: si vedono tutti, un clic aggiunge o toglie
    scelti = st.pills("Istituto", istituti, selection_mode="multi", default=istituti, format_func=breve,
                      key="ppos_ist") or istituti
    tipi = sorted(pos["tipo"].dropna().unique())
    tipi_scelti = st.pills("Tipo", tipi, selection_mode="multi", default=tipi, key="ppos_tipo") or tipi
    raggruppa = st.toggle("Unisci ISIN", value=True, key="ppos_unisci",
                          help="Somma lo stesso prodotto tenuto in più dossier o in più righe (es. PAC + fondo)")
    x = pos[pos["istituto"].isin(scelti) & pos["tipo"].isin(tipi_scelti)].copy()
    if x.empty:
        return
    if raggruppa:
        x = x.groupby(["istituto", "chiave"], as_index=False).agg(isin=("isin", "first"),
            prodotto=("prodotto", "first"), tipo=("tipo", "first"), data=("data", "max"),
            valore_carico=("valore_carico", lambda c: c.sum(min_count=1)), valore_mercato=("valore_mercato", "sum"))
    x["guadagno"] = x["valore_mercato"] - x["valore_carico"]
    x["perc"] = x["guadagno"] / x["valore_carico"].where(x["valore_carico"].abs() > 0.01)
    totale = float(pos["valore_mercato"].sum())
    x["peso"] = x["valore_mercato"] / totale if totale else None

    k = st.columns(4)
    con_costo = x[x["valore_carico"].notna()]
    costo, valore = float(con_costo["valore_carico"].sum()), float(con_costo["valore_mercato"].sum())
    k[0].metric("💶 Costo di carico", _euro(costo))
    k[1].metric("📊 Valore oggi", _euro(float(x["valore_mercato"].sum())))
    k[2].metric("🌱 Guadagno dall'acquisto", _euro(valore - costo),
                f"{(valore - costo) / costo:+.1%}".replace(".", ",") if costo else None,
                help="Solo i prodotti di cui si conosce il costo")
    k[3].metric("🔢 Prodotti", f"{len(x)}")

    vista = x.sort_values("guadagno", ascending=False, na_position="last")[
        ["istituto", "prodotto", "isin", "tipo", "valore_carico", "valore_mercato", "guadagno", "perc", "peso"]]
    vista.columns = ["Istituto", "Prodotto", "ISIN", "Tipo", "Costo", "Valore", "Guadagno", "%", "Peso"]
    vista["ISIN"] = vista["ISIN"].fillna("").replace("None", "")
    st.dataframe(vista, hide_index=True, width="stretch", height=min(38 * (len(vista) + 1) + 3, 600),
                 column_config={
                     "Costo": st.column_config.NumberColumn(format="euro"),
                     "Valore": st.column_config.NumberColumn(format="euro"),
                     "Guadagno": st.column_config.NumberColumn(format="euro"),
                     "%": st.column_config.NumberColumn(format="percent"),
                     "Peso": st.column_config.ProgressColumn(format="percent", min_value=0,
                                                             max_value=float(vista["Peso"].max() or 1))})
    date_ = ", ".join(f"{i} {pd.to_datetime(d):%d/%m/%Y}" for i, d in
                      pos.groupby("istituto")["data"].max().items())
    senza = int(x["valore_carico"].isna().sum())
    if senza:
        st.caption(f"⚠️ {senza} prodotti senza costo (valore {_euro(x.loc[x['valore_carico'].isna(), 'valore_mercato'].sum())}): "
                   "compaiono in fondo, senza guadagno. Puoi indicare quanto hai versato in ✏️ qui sopra.")
    st.caption(f"Posizioni al: {date_}. Peso = valore del prodotto sul totale delle posizioni caricate. Fineco "
               "include commissioni e diritti nel prezzo di carico; per i titoli in dollari la percentuale "
               "comprende l'effetto del cambio.")

    # i 10 migliori e i 10 peggiori per guadagno in euro
    if len(x) > 4:
        top = pd.concat([x.nlargest(10, "guadagno"), x.nsmallest(10, "guadagno")]).drop_duplicates(
            subset=["istituto", "chiave"])
        nomi = [str(n or "")[:30] for n in top["prodotto"]]
        conta = Counter(nomi)
        top["nome"] = [n + (" · " + str(k)[-4:] if conta[n] > 1 else "") for n, k in zip(nomi, top["chiave"])]
        top["segno"] = top["guadagno"].map(lambda g: "positivo" if g >= 0 else "negativo")
        graf = alt.Chart(top).mark_bar().encode(
            y=alt.Y("nome:N", sort="-x", title=None, axis=alt.Axis(labelLimit=240)),
            x=alt.X("guadagno:Q", title="Guadagno dall'acquisto (€)"),
            color=alt.Color("segno:N", legend=None,
                            scale=alt.Scale(domain=["positivo", "negativo"], range=["#2e7d32", "#7B1E3A"])),
            tooltip=[alt.Tooltip("prodotto:N", title="Prodotto"), alt.Tooltip("istituto:N", title="Istituto"),
                     alt.Tooltip("guadagno:Q", title="€", format=",.0f"),
                     alt.Tooltip("perc:Q", title="%", format="+.1%")])
        st.markdown("###### I 10 prodotti che hanno guadagnato di più e i 10 che hanno perso di più")
        st.altair_chart(graf.properties(height=22 * len(top) + 20), width="stretch")
