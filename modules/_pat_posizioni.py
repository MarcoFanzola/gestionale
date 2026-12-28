"""Dettaglio per prodotto: le posizioni (titoli, fondi, ETF, certificati…) con costo di carico e valore di mercato,
come le danno le banche. Serve a vedere il guadagno o la perdita di ogni prodotto dall'acquisto; le fotografie
salvate restano anche per gli anni seguenti (rendimento nell'anno per prodotto)."""
from __future__ import annotations

import re
from datetime import date

import altair as alt
import pandas as pd
import streamlit as st

import database as db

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
"""

TIPI_FINECO = {"Azione": "Azione", "ETF": "ETF", "Fondo": "Fondo", "Fondo PAC": "Fondo (PAC)",
               "Obbligazione": "Obbligazione", "Certificato": "Certificato"}


def init_db(conn) -> None:
    conn.executescript(SCHEMA)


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
        "valore_carico": d["Valore di carico"].map(_num), "valore_mercato": d["Valore di mercato €"].map(_num)})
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


def sezione_dettaglio() -> None:
    """Sottosezione: guadagno o perdita di ogni prodotto rispetto al prezzo di carico."""
    st.caption("Per ogni titolo, fondo, ETF o certificato: **quanto hai pagato** (prezzo medio di carico, compresi "
               "tutti i versamenti dei piani di accumulo) e **quanto vale oggi**, come li calcolano le banche. È il "
               "guadagno dall'acquisto, non solo di quest'anno. Le posizioni salvate restano: dal prossimo anno "
               "servono anche per il rendimento di ogni prodotto nell'anno.")
    with st.expander("⬆️ Carica le posizioni aggiornate"):
        _carica()
    pos = ultime_posizioni()
    if pos.empty:
        st.info("Carica l'export del portafoglio Fineco e «I miei titoli» Mediobanca per vedere il dettaglio.")
        return
    istituti = sorted(pos["istituto"].unique())
    c = st.columns([2, 2, 1])
    scelti = c[0].multiselect("Istituto", istituti, default=istituti, key="ppos_ist")
    tipi = sorted(pos["tipo"].dropna().unique())
    tipi_scelti = c[1].multiselect("Tipo", tipi, default=tipi, key="ppos_tipo")
    raggruppa = c[2].toggle("Unisci ISIN", value=True, key="ppos_unisci",
                            help="Somma lo stesso prodotto tenuto in più dossier o in più righe (es. PAC + fondo)")
    x = pos[pos["istituto"].isin(scelti) & pos["tipo"].isin(tipi_scelti)].copy()
    if x.empty:
        return
    x["chiave"] = x["isin"].where(x["isin"].notna() & (x["isin"].astype(str).str.len() > 5), x["prodotto"])
    if raggruppa:
        x = x.groupby(["istituto", "chiave"], as_index=False).agg(isin=("isin", "first"),
            prodotto=("prodotto", "first"), tipo=("tipo", "first"), data=("data", "max"),
            valore_carico=("valore_carico", "sum"), valore_mercato=("valore_mercato", "sum"))
    x["guadagno"] = x["valore_mercato"] - x["valore_carico"]
    x["perc"] = x["guadagno"] / x["valore_carico"].where(x["valore_carico"].abs() > 0.01)
    totale = float(pos["valore_mercato"].sum())
    x["peso"] = x["valore_mercato"] / totale if totale else None

    k = st.columns(4)
    costo, valore = float(x["valore_carico"].sum()), float(x["valore_mercato"].sum())
    k[0].metric("💶 Costo di carico", _euro(costo))
    k[1].metric("📊 Valore oggi", _euro(valore))
    k[2].metric("🌱 Guadagno dall'acquisto", _euro(valore - costo),
                f"{(valore - costo) / costo:+.1%}".replace(".", ",") if costo else None)
    k[3].metric("🔢 Prodotti", f"{len(x)}")

    vista = x.sort_values("guadagno", ascending=False)[
        ["istituto", "prodotto", "isin", "tipo", "valore_carico", "valore_mercato", "guadagno", "perc", "peso"]]
    vista.columns = ["Istituto", "Prodotto", "ISIN", "Tipo", "Costo", "Valore", "Guadagno", "%", "Peso"]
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
    st.caption(f"Posizioni al: {date_}. Peso = valore del prodotto sul totale delle posizioni caricate. Fineco "
               "include commissioni e diritti nel prezzo di carico; per i titoli in dollari la percentuale "
               "comprende l'effetto del cambio.")

    # i 10 migliori e i 10 peggiori per guadagno in euro
    if len(x) > 4:
        top = pd.concat([x.nlargest(10, "guadagno"), x.nsmallest(10, "guadagno")]).drop_duplicates(
            subset=["istituto", "chiave"])
        top["nome"] = top["prodotto"].str.slice(0, 30)
        doppi = top["nome"].duplicated(keep=False)
        top.loc[doppi, "nome"] = top.loc[doppi, "nome"] + " · " + top.loc[doppi, "chiave"].astype(str).str[-4:]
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
