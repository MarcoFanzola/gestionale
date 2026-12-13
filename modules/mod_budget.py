"""Gestione Patrimoniale e Spese: spese ed entrate, riepiloghi (e, nei prossimi passi,
patrimonio per istituto ed estratti conto)."""
from __future__ import annotations

import io
from collections import Counter
from datetime import date, datetime

import altair as alt
import pandas as pd
import streamlit as st

import database as db
from modules import _pat_banche as banche
from modules import _pat_controllo as controllo
from modules import _pat_patrimonio as patrimonio
from modules import _pat_regole as regole

MODULE_INFO = {
    "titolo": "Gestione Patrimoniale e Spese",
    "icona": "💼",
    "ordine": 30,
    "categorie_documenti": ["Estratti conto", "Investimenti", "Ricevute e scontrini"],
}

USCITA, ENTRATA = "➖ Uscita", "➕ Entrata"
TIPI = ["Spesa corrente", "Tasse", "Investimento", "Entrata", "Giroconto"]
TIPI_USCITA = ["Spesa corrente", "Tasse", "Investimento", "Giroconto"]
MESI = ["Gennaio", "Febbraio", "Marzo", "Aprile", "Maggio", "Giugno", "Luglio", "Agosto",
        "Settembre", "Ottobre", "Novembre", "Dicembre"]

CATEGORIE_INIZIALI = [  # nome, tipo, icona
    ("Casa e utenze", "Spesa corrente", "🏠"),
    ("Spesa alimentare", "Spesa corrente", "🛒"),
    ("Ristoranti e bar", "Spesa corrente", "🍽️"),
    ("Auto e moto", "Spesa corrente", "🚗"),
    ("Viaggi e vacanze", "Spesa corrente", "✈️"),
    ("Salute e benessere", "Spesa corrente", "🩺"),
    ("Sport e palestra", "Spesa corrente", "🏋️"),
    ("Abbigliamento e cura della persona", "Spesa corrente", "👔"),
    ("Abbonamenti e digitale", "Spesa corrente", "📺"),
    ("Vino e cantina", "Spesa corrente", "🍷"),
    ("Regali e donazioni", "Spesa corrente", "🎁"),
    ("Assicurazioni", "Spesa corrente", "🛡️"),
    ("Contanti", "Spesa corrente", "💵"),
    ("Commissioni bancarie", "Spesa corrente", "🏦"),
    ("Altro", "Spesa corrente", "📦"),
    ("Tasse e imposte", "Tasse", "🏛️"),
    ("Investimenti", "Investimento", "📈"),
    ("Stipendio", "Entrata", "💼"),
    ("Rimborsi", "Entrata", "↩️"),
    ("Rendite finanziarie", "Entrata", "💹"),
    ("Altre entrate", "Entrata", "➕"),
    ("Giroconto", "Giroconto", "🔁"),
]
METODI_INIZIALI = [  # nome, tipo, attivo
    ("Bonifico", "Conto", 1), ("Carta Fineco", "Carta", 1), ("Carta K&H", "Carta", 1),
    ("Carta Wise", "Carta", 1), ("Bancomat", "Carta", 1), ("Contanti", "Contanti", 1),
    ("Assegno", "Conto", 0), ("Visa (storico)", "Carta", 0), ("Carta (storico)", "Carta", 0),
]
# Nomi delle colonne del vecchio file Excel -> metodo
ALIAS_METODI = {"VISA": "Visa (storico)", "CARTA": "Carta (storico)", "BONIFICO": "Bonifico",
                "CARTA FINECO": "Carta Fineco", "CARTA K&H": "Carta K&H", "CARTA WISE": "Carta Wise",
                "BANCOMAT": "Bancomat", "ASSEGNO": "Assegno", "CONTANTI": "Contanti"}

SCHEMA = """
CREATE TABLE IF NOT EXISTS pat_categorie (
    id      INTEGER PRIMARY KEY AUTOINCREMENT,
    nome    TEXT NOT NULL UNIQUE,
    tipo    TEXT NOT NULL,
    icona   TEXT,
    ordine  INTEGER DEFAULT 0,
    attiva  INTEGER DEFAULT 1
);
CREATE TABLE IF NOT EXISTS pat_metodi (
    id      INTEGER PRIMARY KEY AUTOINCREMENT,
    nome    TEXT NOT NULL UNIQUE,
    tipo    TEXT,
    ordine  INTEGER DEFAULT 0,
    attivo  INTEGER DEFAULT 1
);
CREATE TABLE IF NOT EXISTS pat_movimenti (
    id            INTEGER PRIMARY KEY AUTOINCREMENT,
    data          TEXT NOT NULL,
    descrizione   TEXT NOT NULL,
    importo       REAL NOT NULL,
    categoria_id  INTEGER REFERENCES pat_categorie(id),
    metodo_id     INTEGER REFERENCES pat_metodi(id),
    note          TEXT,
    origine       TEXT DEFAULT 'manuale',
    creato        TEXT DEFAULT (datetime('now','localtime'))
);
CREATE INDEX IF NOT EXISTS idx_pat_mov_data ON pat_movimenti(data);
"""


def init_db(conn):
    conn.executescript(SCHEMA)
    patrimonio.init_db(conn)
    # categorie iniziali (anche quelle aggiunte dopo la prima installazione)
    esistenti = {r[0] for r in conn.execute("SELECT nome FROM pat_categorie")}
    conn.executemany("INSERT INTO pat_categorie (nome, tipo, icona, ordine) VALUES (?,?,?,?)",
                     [(n, t, i, k) for k, (n, t, i) in enumerate(CATEGORIE_INIZIALI) if n not in esistenti])
    if not conn.execute("SELECT COUNT(*) FROM pat_metodi").fetchone()[0]:
        conn.executemany("INSERT INTO pat_metodi (nome, tipo, attivo, ordine) VALUES (?,?,?,?)",
                         [(n, t, a, k) for k, (n, t, a) in enumerate(METODI_INIZIALI)])


# ==========================================================================
# Utilità
# ==========================================================================
def _euro(x) -> str:
    if x is None or pd.isna(x):
        return ""
    return f"€ {x:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


def _euro0(x) -> str:
    return f"€ {x:,.0f}".replace(",", ".")


def _flash(msg: str, icona: str = "✅") -> None:
    st.session_state.setdefault("_pat_flash", []).append((msg, icona))


def _mostra_flash() -> None:
    for msg, icona in st.session_state.pop("_pat_flash", []):
        st.toast(msg, icon=icona)


def _categorie(solo_attive=True) -> list[dict]:
    filtro = "WHERE attiva=1" if solo_attive else ""
    return db.leggi(f"SELECT * FROM pat_categorie {filtro} ORDER BY ordine, nome")


def _metodi(solo_attivi=True) -> list[dict]:
    filtro = "WHERE attivo=1" if solo_attivi else ""
    return db.leggi(f"SELECT * FROM pat_metodi {filtro} ORDER BY ordine, nome")


def _etichetta_cat(c: dict) -> str:
    return f"{c['icona'] or ''} {c['nome']}".strip()


def esercente(descrizione: str) -> str:
    """Parte della descrizione che identifica l'esercente (prima di ' - ')."""
    return (descrizione or "").split(" - ")[0].strip().upper()


def suggerisci_categoria(descrizione: str) -> str | None:
    """Categoria più usata in passato per lo stesso esercente, altrimenti regole generiche."""
    chiave = esercente(descrizione)
    if not chiave:
        return None
    # prova con l'esercente intero, poi togliendo una parola alla volta dalla fine
    # (es. "COLLE SAN GIUSEPPE ALSENO" -> "COLLE SAN GIUSEPPE"), escluse le entrate
    parole = chiave.split()
    for n in range(len(parole), 0, -1):
        prova = " ".join(parole[:n])
        if len(prova) < 4:
            break
        righe = db.leggi("""SELECT c.nome FROM pat_movimenti m JOIN pat_categorie c ON c.id=m.categoria_id
                            WHERE c.tipo != 'Entrata' AND (upper(m.descrizione)=? OR upper(m.descrizione) LIKE ?)
                            ORDER BY m.data DESC LIMIT 50""", (prova, prova + " %"))
        if righe:
            return Counter(r["nome"] for r in righe).most_common(1)[0][0]
    return regole.categoria_da_regole(descrizione)


def movimenti_df() -> pd.DataFrame:
    df = db.leggi_df("""SELECT m.id, m.data, m.descrizione, m.importo, c.nome AS categoria, c.tipo,
                               me.nome AS metodo, m.note, m.origine
                        FROM pat_movimenti m
                        LEFT JOIN pat_categorie c ON c.id=m.categoria_id
                        LEFT JOIN pat_metodi me ON me.id=m.metodo_id
                        ORDER BY m.data DESC, m.id DESC""")
    df["data"] = pd.to_datetime(df["data"], errors="coerce")
    df["anno"] = df["data"].dt.year
    df["mese"] = df["data"].dt.month
    df["tipo"] = df["tipo"].fillna("Spesa corrente")
    return df


def _ids(tabella: str) -> dict:
    return {r["nome"]: r["id"] for r in db.leggi(f"SELECT id, nome FROM {tabella}")}


# ==========================================================================
# Intestazione con i numeri principali
# ==========================================================================
def _kpi(df: pd.DataFrame) -> None:
    oggi = date.today()
    spese = df[df["tipo"].isin(["Spesa corrente", "Tasse"])]
    anno = spese[spese["anno"] == oggi.year]
    mese = anno[anno["mese"] == oggi.month]
    prec = spese[spese["anno"] == oggi.year - 1]
    media = anno["importo"].sum() / oggi.month
    media_prec = prec["importo"].sum() / 12 if len(prec) else None
    entrate = df[(df["tipo"] == "Entrata") & (df["anno"] == oggi.year)]["importo"].sum()
    pat, quando = patrimonio.patrimonio_totale()
    c = st.columns(5 if pat else 4)
    if pat:
        c[4].metric("🏦 Patrimonio", _euro0(pat), help=f"Ultimo aggiornamento: {quando:%d/%m/%Y}")
    c[0].metric(f"🧾 Spese di {MESI[oggi.month - 1].lower()}", _euro0(mese["importo"].sum()),
                help="Spese correnti + tasse del mese in corso")
    c[1].metric(f"📅 Spese {oggi.year}", _euro0(anno["importo"].sum()),
                help="Spese correnti + tasse dall'inizio dell'anno")
    delta = None
    if media_prec:
        delta = f"{(media - media_prec) / media_prec:+.1%} vs {oggi.year - 1}".replace(".", ",")
    c[2].metric("📊 Media mensile", _euro0(media), delta, delta_color="inverse")
    c[3].metric(f"💰 Entrate {oggi.year}", _euro0(entrate))


# ==========================================================================
# Sezione: nuovo movimento
# ==========================================================================
def _al_cambio_descrizione(v: int) -> None:
    desc = st.session_state.get(f"pm_desc_{v}", "")
    cat = suggerisci_categoria(desc)
    if cat:
        cats = {c["nome"]: c for c in _categorie()}
        if cat in cats:
            tipo = cats[cat]["tipo"]
            st.session_state[f"pm_verso_{v}"] = ENTRATA if tipo == "Entrata" else USCITA
            st.session_state[f"pm_cat_{v}"] = _etichetta_cat(cats[cat])
            st.session_state[f"pm_sugg_{v}"] = cat


def sezione_nuovo() -> None:
    v = st.session_state.setdefault("pm_versione", 0)
    cats = _categorie()
    metodi = _metodi()
    st.session_state.setdefault(f"pm_verso_{v}", USCITA)
    verso = st.segmented_control("Tipo di movimento", [USCITA, ENTRATA], key=f"pm_verso_{v}",
                                 label_visibility="collapsed") or USCITA
    c1, c2 = st.columns([1, 3])
    data_mov = c1.date_input("Data", value=date.today(), format="DD/MM/YYYY", key=f"pm_data_{v}")
    c2.text_input("Descrizione", key=f"pm_desc_{v}", placeholder="es. ESSELUNGA - SPESA SETTIMANALE",
                  on_change=_al_cambio_descrizione, args=(v,),
                  help="Come nel tuo file: esercente, poi ' - ' e il dettaglio. "
                       "Premi Invio: la categoria viene proposta da sola in base alle spese passate.")
    c3, c4, c5 = st.columns([1, 1.4, 1.6])
    importo = c3.number_input("Importo €", min_value=0.0, step=1.0, format="%.2f", key=f"pm_imp_{v}")
    opz_metodi = [m["nome"] for m in metodi]
    metodo = c4.selectbox("Metodo di pagamento", opz_metodi, key=f"pm_met_{v}")
    filtrate = [c for c in cats if (c["tipo"] == "Entrata") == (verso == ENTRATA)]
    etichette = [_etichetta_cat(c) for c in filtrate]
    if st.session_state.get(f"pm_cat_{v}") not in etichette:
        st.session_state.pop(f"pm_cat_{v}", None)
    scelta = c5.selectbox("Categoria", etichette, index=None, placeholder="Scegli…", key=f"pm_cat_{v}")
    if sugg := st.session_state.get(f"pm_sugg_{v}"):
        c5.caption(f"💡 Proposta in base alle spese passate: **{sugg}**")
    note = st.text_input("Note (facoltative)", key=f"pm_note_{v}")

    if st.button("💾 Salva movimento", type="primary", key=f"pm_salva_{v}"):
        desc = st.session_state.get(f"pm_desc_{v}", "").strip()
        errori = []
        if not desc:
            errori.append("la descrizione")
        if not importo:
            errori.append("l'importo")
        if not scelta:
            errori.append("la categoria")
        if errori:
            st.error("Manca " + ", ".join(errori) + ".")
        else:
            cat = filtrate[etichette.index(scelta)]
            db.esegui("""INSERT INTO pat_movimenti (data, descrizione, importo, categoria_id, metodo_id, note)
                         VALUES (?,?,?,?,?,?)""",
                      (data_mov.isoformat(), desc.upper(), round(importo, 2), cat["id"],
                       _ids("pat_metodi").get(metodo), note.strip() or None))
            _flash(f"Salvato: {desc.upper()} · {_euro(importo)}")
            st.session_state["pm_versione"] = v + 1
            st.rerun()

    st.divider()
    st.markdown("##### Ultimi movimenti inseriti")
    ultimi = db.leggi_df("""SELECT m.data AS Data, m.descrizione AS Descrizione, m.importo AS Importo,
                                   c.nome AS Categoria, me.nome AS Metodo
                            FROM pat_movimenti m LEFT JOIN pat_categorie c ON c.id=m.categoria_id
                            LEFT JOIN pat_metodi me ON me.id=m.metodo_id
                            ORDER BY m.id DESC LIMIT 10""")
    if ultimi.empty:
        st.info("Nessun movimento ancora. Puoi importare il tuo storico dalla sezione 📥 Importa / Esporta.")
    else:
        ultimi["Data"] = pd.to_datetime(ultimi["Data"]).dt.strftime("%d/%m/%Y")
        ultimi["Importo"] = ultimi["Importo"].map(_euro)
        st.dataframe(ultimi, hide_index=True, width="stretch")


# ==========================================================================
# Sezione: elenco movimenti (filtri + modifica)
# ==========================================================================
def sezione_movimenti(df: pd.DataFrame) -> None:
    if df.empty:
        st.info("Nessun movimento.")
        return
    anni = sorted(df["anno"].dropna().astype(int).unique(), reverse=True)
    with st.expander("🔎 Ricerca e filtri", expanded=True):
        c = st.columns([1, 1, 2])
        anno = c[0].selectbox("Anno", ["Tutti"] + anni, key="pv_anno")
        mese = c[1].selectbox("Mese", ["Tutti"] + MESI, key="pv_mese")
        testo = c[2].text_input("Cerca nella descrizione", key="pv_testo")
        c = st.columns(3)
        f_tipi = c[0].multiselect("Tipo", TIPI, key="pv_tipi", placeholder="Tutti")
        f_cat = c[1].multiselect("Categoria", [x["nome"] for x in _categorie(False)], key="pv_cat", placeholder="Tutte")
        f_met = c[2].multiselect("Metodo", [x["nome"] for x in _metodi(False)], key="pv_met", placeholder="Tutti")
    vista = df
    if anno != "Tutti":
        vista = vista[vista["anno"] == anno]
    if mese != "Tutti":
        vista = vista[vista["mese"] == MESI.index(mese) + 1]
    if testo:
        vista = vista[vista["descrizione"].str.contains(testo, case=False, na=False, regex=False)]
    if f_tipi:
        vista = vista[vista["tipo"].isin(f_tipi)]
    if f_cat:
        vista = vista[vista["categoria"].isin(f_cat)]
    if f_met:
        vista = vista[vista["metodo"].isin(f_met)]

    usc = vista[vista["tipo"] != "Entrata"]["importo"].sum()
    ent = vista[vista["tipo"] == "Entrata"]["importo"].sum()
    st.markdown(f"**{len(vista)}** movimenti · uscite **{_euro(usc)}**"
                + (f" · entrate **{_euro(ent)}**" if ent else ""))
    if len(vista) > 2000:
        st.caption("Ne mostro i 2.000 più recenti: usa i filtri per restringere.")
        vista = vista.head(2000)

    tabella = vista[["id", "data", "descrizione", "importo", "categoria", "metodo", "note"]].copy()
    tabella.insert(0, "elimina", False)
    modificata = st.data_editor(
        tabella, hide_index=True, width="stretch", key=f"pv_editor_{st.session_state.get('pv_ver', 0)}",
        disabled=["id"],
        column_config={
            "elimina": st.column_config.CheckboxColumn("🗑️", width="small"),
            "id": None,
            "data": st.column_config.DateColumn("Data", format="DD/MM/YYYY"),
            "descrizione": st.column_config.TextColumn("Descrizione", width="large"),
            "importo": st.column_config.NumberColumn("Importo €", format="%.2f", min_value=0),
            "categoria": st.column_config.SelectboxColumn("Categoria",
                                                          options=[x["nome"] for x in _categorie(False)]),
            "metodo": st.column_config.SelectboxColumn("Metodo", options=[x["nome"] for x in _metodi(False)]),
            "note": st.column_config.TextColumn("Note"),
        })
    stato = st.session_state.get(f"pv_editor_{st.session_state.get('pv_ver', 0)}", {})
    cambiate = stato.get("edited_rows", {})
    da_eliminare = modificata[modificata["elimina"]]["id"].tolist()
    if cambiate:
        c1, c2 = st.columns([1, 4])
        if c1.button("💾 Salva modifiche", type="primary"):
            cid, mid = _ids("pat_categorie"), _ids("pat_metodi")
            with db.connessione() as conn:
                for pos, _ in cambiate.items():
                    r = modificata.iloc[int(pos)]
                    if r["elimina"]:
                        continue
                    conn.execute("""UPDATE pat_movimenti SET data=?, descrizione=?, importo=?, categoria_id=?,
                                    metodo_id=?, note=? WHERE id=?""",
                                 (pd.to_datetime(r["data"]).date().isoformat(), str(r["descrizione"]).upper(),
                                  float(r["importo"] or 0), cid.get(r["categoria"]), mid.get(r["metodo"]),
                                  (r["note"] or None) if isinstance(r["note"], str) else None, int(r["id"])))
                for i in da_eliminare:
                    conn.execute("DELETE FROM pat_movimenti WHERE id=?", (int(i),))
            _flash("Modifiche salvate.")
            st.session_state["pv_ver"] = st.session_state.get("pv_ver", 0) + 1
            st.rerun()
        c2.caption(f"{len(cambiate)} righe modificate"
                   + (f", {len(da_eliminare)} da eliminare" if da_eliminare else ""))


# ==========================================================================
# Sezione: riepilogo per mese / anno
# ==========================================================================
def _tabella_mesi(df: pd.DataFrame, anno: int) -> pd.DataFrame:
    d = df[df["anno"] == anno]
    righe = []
    for m in range(1, 13):
        x = d[d["mese"] == m]
        if x.empty and (anno, m) > (date.today().year, date.today().month):
            continue
        tot = {t: x[x["tipo"] == t]["importo"].sum() for t in TIPI}
        righe.append({"Mese": MESI[m - 1], "Spese correnti": tot["Spesa corrente"], "Tasse": tot["Tasse"],
                      "Investimenti": tot["Investimento"], "Entrate": tot["Entrata"],
                      "Risparmio": tot["Entrata"] - tot["Spesa corrente"] - tot["Tasse"]})
    t = pd.DataFrame(righe)
    if not t.empty:
        somma = t.drop(columns="Mese").sum()
        t.loc[len(t)] = {"Mese": "TOTALE", **somma.to_dict()}
    return t


def sezione_riepilogo(df: pd.DataFrame) -> None:
    if df.empty:
        st.info("Nessun movimento.")
        return
    anni = sorted(df["anno"].dropna().astype(int).unique(), reverse=True)
    c1, c2 = st.columns([1, 3])
    anno = c1.selectbox("Anno", anni, key="pr_anno")
    t = _tabella_mesi(df, anno)
    if not (df[(df["anno"] == anno) & (df["tipo"] == "Entrata")]["importo"].sum()):
        t = t.drop(columns=["Entrate", "Risparmio"])
    if "Investimenti" in t and not t["Investimenti"].sum():
        t = t.drop(columns=["Investimenti"])
    st.dataframe(t.style.format({k: _euro for k in t.columns if k != "Mese"})
                 .apply(lambda r: ["font-weight:700" if r["Mese"] == "TOTALE" else "" for _ in r], axis=1),
                 hide_index=True, width="stretch", height=38 + 35 * len(t))

    d = df[(df["anno"] == anno) & df["tipo"].isin(["Spesa corrente", "Tasse"])]
    if d.empty:
        return
    st.markdown("##### Spese per categoria")
    mesi_opz = ["Tutto l'anno"] + [MESI[m - 1] for m in sorted(d["mese"].unique())]
    periodo = st.segmented_control("Periodo", mesi_opz, default="Tutto l'anno", key=f"pr_periodo_{anno}",
                                   label_visibility="collapsed") or "Tutto l'anno"
    if periodo != "Tutto l'anno":
        d = d[d["mese"] == MESI.index(periodo) + 1]
    per_cat = d.groupby("categoria", dropna=False)["importo"].sum().sort_values(ascending=False).reset_index()
    per_cat["categoria"] = per_cat["categoria"].fillna("(senza categoria)")
    grafico = alt.Chart(per_cat).mark_bar(color="#1b2440", cornerRadiusEnd=3).encode(
        x=alt.X("importo:Q", title="€"), y=alt.Y("categoria:N", sort="-x", title=None),
        tooltip=[alt.Tooltip("categoria:N", title="Categoria"), alt.Tooltip("importo:Q", title="€", format=",.2f")])
    c1, c2 = st.columns([3, 2])
    c1.altair_chart(grafico.properties(height=max(200, 26 * len(per_cat))), width="stretch")
    per_met = d.groupby("metodo", dropna=False)["importo"].sum().sort_values(ascending=False).reset_index()
    per_met.columns = ["Metodo di pagamento", "Totale"]
    per_met["Totale"] = per_met["Totale"].map(_euro)
    c2.dataframe(per_met, hide_index=True, width="stretch")
    per_cat.columns = ["Categoria", "Totale"]
    per_cat["Quota"] = (per_cat["Totale"] / per_cat["Totale"].sum()).map(lambda x: f"{x:.1%}".replace(".", ","))
    per_cat["Totale"] = per_cat["Totale"].map(_euro)
    c2.dataframe(per_cat, hide_index=True, width="stretch")


def spese_annue(df: pd.DataFrame) -> pd.DataFrame:
    """Come il foglio 'SPESE ANNUE': totale spese (correnti + tasse), media mensile, variazione."""
    oggi = date.today()
    d = df[df["tipo"].isin(["Spesa corrente", "Tasse"])]
    righe = []
    for anno in sorted(d["anno"].dropna().astype(int).unique(), reverse=True):
        x = d[d["anno"] == anno]
        mesi = oggi.month if anno == oggi.year else 12
        righe.append({"Anno": anno, "Spese correnti": x[x["tipo"] == "Spesa corrente"]["importo"].sum(),
                      "Tasse": x[x["tipo"] == "Tasse"]["importo"].sum(), "Totale": x["importo"].sum(),
                      "Mesi": mesi})
    t = pd.DataFrame(righe)
    if t.empty:
        return t
    t["Media mese"] = t["Totale"] / t["Mesi"]
    t["% su anno prec."] = t["Media mese"] / t["Media mese"].shift(-1) - 1
    return t


def sezione_annue(df: pd.DataFrame) -> None:
    t = spese_annue(df)
    if t.empty:
        st.info("Nessuna spesa.")
        return
    oggi = date.today()
    st.caption("Spese correnti + tasse (investimenti, giroconti ed entrate esclusi). "
               f"Per il {oggi.year} la media è calcolata sui {oggi.month} mesi fino a oggi e la variazione "
               "confronta le medie mensili.")
    vista = t.copy()
    vista["Anno"] = vista.apply(lambda r: f"{int(r['Anno'])} ({int(r['Mesi'])} mesi)" if r["Mesi"] != 12 else str(int(r["Anno"])),
                                axis=1)
    vista = vista.drop(columns="Mesi")
    vista["% su anno prec."] = vista["% su anno prec."].map(
        lambda v: "" if v is None or pd.isna(v) else f"{v:+.1%}".replace(".", ","))

    def colore(v):
        if not v:
            return ""
        return "color:#c62828" if v.startswith("+") else "color:#2e7d32"

    st.dataframe(vista.style.format({"Spese correnti": _euro, "Tasse": _euro, "Totale": _euro,
                                     "Media mese": _euro,
                                     })
                 .map(colore, subset=["% su anno prec."]),
                 hide_index=True, width="stretch", height=min(40 + 35 * len(vista), 700))
    grafico = alt.Chart(t).mark_bar(color="#7B1E3A", cornerRadiusEnd=3).encode(
        x=alt.X("Anno:O", title=None), y=alt.Y("Media mese:Q", title="Media mensile €"),
        tooltip=[alt.Tooltip("Anno:O"), alt.Tooltip("Totale:Q", format=",.0f"),
                 alt.Tooltip("Media mese:Q", format=",.0f")])
    st.altair_chart(grafico.properties(height=280), width="stretch")


# ==========================================================================
# Sezione: categorie e metodi di pagamento
# ==========================================================================
def sezione_impostazioni() -> None:
    st.markdown("##### Categorie")
    st.caption("Il **tipo** decide dove finisce la categoria nei riepiloghi: Spesa corrente, Tasse, "
               "Investimento, Entrata o Giroconto (trasferimento tra conti tuoi, non conteggiato).")
    cats = db.leggi_df("SELECT id, icona, nome, tipo, attiva FROM pat_categorie ORDER BY ordine, nome")
    cats["attiva"] = cats["attiva"].astype(bool)
    ed = st.data_editor(cats, hide_index=True, num_rows="dynamic", width="stretch", key="pi_cat",
                        column_config={"id": None, "icona": st.column_config.TextColumn("Icona", width="small"),
                                       "nome": "Nome", "tipo": st.column_config.SelectboxColumn("Tipo", options=TIPI,
                                                                                                required=True),
                                       "attiva": "Attiva"})
    st.markdown("##### Metodi di pagamento")
    met = db.leggi_df("SELECT id, nome, tipo, attivo FROM pat_metodi ORDER BY ordine, nome")
    met["attivo"] = met["attivo"].astype(bool)
    em = st.data_editor(met, hide_index=True, num_rows="dynamic", width="stretch", key="pi_met",
                        column_config={"id": None, "nome": "Nome",
                                       "tipo": st.column_config.SelectboxColumn(
                                           "Tipo", options=["Carta", "Conto", "Contanti", "Altro"]),
                                       "attivo": "Attivo"})
    st.caption("Disattiva invece di eliminare: i movimenti già registrati conservano categoria e metodo.")
    if st.button("💾 Salva categorie e metodi", type="primary"):
        with db.connessione() as conn:
            for k, r in ed.reset_index(drop=True).iterrows():
                if not str(r["nome"] or "").strip():
                    continue
                if pd.isna(r["id"]):
                    conn.execute("INSERT OR IGNORE INTO pat_categorie (nome, tipo, icona, ordine, attiva) "
                                 "VALUES (?,?,?,?,?)", (r["nome"].strip(), r["tipo"] or "Spesa corrente",
                                                        r["icona"], k, int(bool(r["attiva"]))))
                else:
                    conn.execute("UPDATE pat_categorie SET nome=?, tipo=?, icona=?, ordine=?, attiva=? WHERE id=?",
                                 (r["nome"].strip(), r["tipo"], r["icona"], k, int(bool(r["attiva"])), int(r["id"])))
            for k, r in em.reset_index(drop=True).iterrows():
                if not str(r["nome"] or "").strip():
                    continue
                if pd.isna(r["id"]):
                    conn.execute("INSERT OR IGNORE INTO pat_metodi (nome, tipo, ordine, attivo) VALUES (?,?,?,?)",
                                 (r["nome"].strip(), r["tipo"], k, int(bool(r["attivo"]))))
                else:
                    conn.execute("UPDATE pat_metodi SET nome=?, tipo=?, ordine=?, attivo=? WHERE id=?",
                                 (r["nome"].strip(), r["tipo"], k, int(bool(r["attivo"])), int(r["id"])))
        _flash("Categorie e metodi salvati.")
        st.rerun()


# ==========================================================================
# Sezione: importa / esporta
# ==========================================================================
def leggi_file_movimenti(file) -> pd.DataFrame:
    """Legge un Excel con colonne Data, Descrizione, Importo, Metodo, Categoria (Note facoltativa)."""
    df = pd.read_excel(file)
    df.columns = [str(c).strip().lower() for c in df.columns]
    mancano = [c for c in ("data", "descrizione", "importo", "metodo") if c not in df.columns]
    if mancano:
        raise ValueError("Nel file mancano le colonne: " + ", ".join(mancano))
    df = df.dropna(subset=["data", "importo"])
    df["data"] = pd.to_datetime(df["data"], dayfirst=True, errors="coerce").dt.date
    df = df.dropna(subset=["data"])
    df["descrizione"] = df["descrizione"].astype(str).str.strip().str.upper()
    df["importo"] = pd.to_numeric(df["importo"], errors="coerce")
    df = df[df["importo"].notna() & (df["importo"] != 0)]
    df["metodo"] = df["metodo"].astype(str).str.strip().map(lambda m: ALIAS_METODI.get(m.upper(), m))
    if "categoria" not in df.columns:
        df["categoria"] = None
    df["categoria"] = df.apply(lambda r: r["categoria"] if isinstance(r["categoria"], str) and r["categoria"].strip()
                               else suggerisci_categoria(r["descrizione"]) or "Altro", axis=1)
    # Importi negativi = rimborsi ricevuti
    neg = df["importo"] < 0
    df.loc[neg, "categoria"] = "Rimborsi"
    df["importo"] = df["importo"].abs().round(2)
    if "note" not in df.columns:
        df["note"] = None
    return df[["data", "descrizione", "importo", "metodo", "categoria", "note"]]


def importa_movimenti(df: pd.DataFrame, origine: str = "import") -> tuple[int, int]:
    """Inserisce i movimenti saltando quelli già presenti (stessa data, descrizione, importo e metodo)."""
    with db.connessione() as conn:
        for nome in set(df["metodo"]) - set(_ids("pat_metodi")):
            conn.execute("INSERT OR IGNORE INTO pat_metodi (nome, tipo, ordine, attivo) VALUES (?, 'Altro', 99, 1)",
                         (nome,))
        for nome in set(df["categoria"]) - set(_ids("pat_categorie")):
            conn.execute("INSERT OR IGNORE INTO pat_categorie (nome, tipo, ordine) VALUES (?, 'Spesa corrente', 99)",
                         (nome,))
    cid, mid = _ids("pat_categorie"), _ids("pat_metodi")
    esistenti = Counter((r["data"], r["descrizione"], round(r["importo"], 2), r["metodo_id"])
                        for r in db.leggi("SELECT data, descrizione, importo, metodo_id FROM pat_movimenti"))
    nuovi, saltati = [], 0
    for r in df.itertuples():
        chiave = (r.data.isoformat(), r.descrizione, round(r.importo, 2), mid[r.metodo])
        if esistenti[chiave] > 0:
            esistenti[chiave] -= 1
            saltati += 1
            continue
        nuovi.append((r.data.isoformat(), r.descrizione, round(r.importo, 2), cid[r.categoria], mid[r.metodo],
                      r.note if isinstance(r.note, str) and r.note.strip() else None, origine))
    db.esegui_molti("""INSERT INTO pat_movimenti (data, descrizione, importo, categoria_id, metodo_id, note, origine)
                       VALUES (?,?,?,?,?,?,?)""", nuovi)
    return len(nuovi), saltati


def esporta_excel(df: pd.DataFrame) -> bytes:
    out = df[["data", "descrizione", "importo", "metodo", "categoria", "tipo", "note"]].copy()
    out["data"] = out["data"].dt.date
    out.columns = ["Data", "Descrizione", "Importo", "Metodo", "Categoria", "Tipo", "Note"]
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        out.sort_values("Data").to_excel(w, index=False, sheet_name="Movimenti")
        ws = w.sheets["Movimenti"]
        for col, larg in zip("ABCDEFG", (12, 45, 12, 16, 30, 16, 30)):
            ws.column_dimensions[col].width = larg
        for cella in ws["A"][1:]:
            cella.number_format = "DD/MM/YYYY"
        for cella in ws["C"][1:]:
            cella.number_format = "#,##0.00"
        ws.freeze_panes = "A2"
    return buf.getvalue()


def sezione_import_export(df: pd.DataFrame) -> None:
    st.markdown("##### 📥 Importa movimenti da Excel")
    st.caption("Puoi caricare:\n"
               "- l'**export dei movimenti del conto Fineco** (.xlsx, così come lo scarichi dal sito): vengono "
               "importate le **entrate** con la categoria già proposta (stipendio, dividendi e cedole, rimborsi, "
               "giroconti dai tuoi altri conti);\n"
               "- un **Excel tuo** con le colonne **Data, Descrizione, Importo, Metodo** (facoltative **Categoria** "
               "e **Note**).\n\n"
               "I movimenti già presenti (stessa data, descrizione, importo e conto) vengono saltati: puoi "
               "reimportare file che si sovrappongono senza creare doppioni.")
    v = st.session_state.get("pie_v", 0)
    file = st.file_uploader("File Excel", type=["xlsx", "xls"], key=f"pie_file_{v}")
    if file:
        info = {}
        try:
            if banche.e_fineco_movimenti(file):
                nuovi, info = banche.leggi_fineco_movimenti(file)
            else:
                file.seek(0)
                nuovi = leggi_file_movimenti(file)
        except Exception as e:
            st.error(f"Non riesco a leggere il file: {e}")
            return
        if nuovi.empty:
            st.warning("Nel file non ho trovato movimenti da importare.")
            return
        testo = (f"Letti **{len(nuovi)}** movimenti dal {nuovi['data'].min():%d/%m/%Y} "
                 f"al {nuovi['data'].max():%d/%m/%Y}")
        if info.get("banca"):
            testo = f"**{info['banca']}** · " + testo.replace("movimenti", "entrate") + \
                    f" · totale {_euro(nuovi['importo'].sum())}"
        st.success(testo)
        if info.get("uscite_ignorate"):
            st.caption(f"Le {info['uscite_ignorate']} uscite del file non vengono importate: serviranno al "
                       "controllo incrociato con le spese che hai già registrato (in preparazione).")
        if info.get("banca"):
            riep = nuovi.groupby("categoria")["importo"].agg(["count", "sum"]).sort_values("sum", ascending=False)
            st.markdown(" · ".join(f"{c}: **{_euro(r['sum'])}** ({int(r['count'])})" for c, r in riep.iterrows()))
        st.caption("Controlla le categorie proposte: puoi cambiarle qui prima di importare.")
        tutte = [c["nome"] for c in _categorie(False)]
        nuovi = st.data_editor(
            nuovi, hide_index=True, width="stretch", height=320, key=f"pie_prev_{v}",
            disabled=["data", "metodo"],
            column_config={"data": st.column_config.DateColumn("Data", format="DD/MM/YYYY"),
                           "descrizione": st.column_config.TextColumn("Descrizione", width="large"),
                           "importo": st.column_config.NumberColumn("Importo €", format="%.2f"),
                           "metodo": "Conto / metodo",
                           "categoria": st.column_config.SelectboxColumn("Categoria", options=tutte, required=True),
                           "note": "Note"})
        if st.button(f"⬆️ Importa {len(nuovi)} movimenti", type="primary"):
            db.backup(f"prima_import_spese_{datetime.now():%Y%m%d_%H%M}.db")
            with db.connessione() as conn:
                for nome in set(nuovi["metodo"]) - set(_ids("pat_metodi")):
                    tipo = "Conto" if nome.lower().startswith("conto") else "Altro"
                    conn.execute("INSERT OR IGNORE INTO pat_metodi (nome, tipo, ordine, attivo) VALUES (?,?,50,1)",
                                 (nome, tipo))
            n, saltati = importa_movimenti(nuovi, "estratto " + info["banca"] if info.get("banca") else "import")
            _flash(f"Importati {n} movimenti" + (f" ({saltati} già presenti, saltati)" if saltati else "") + ".", "📥")
            st.session_state["pie_v"] = v + 1
            st.rerun()
    st.divider()
    st.markdown("##### 📤 Esporta tutti i movimenti")
    if df.empty:
        st.caption("Nessun movimento da esportare.")
    else:
        st.download_button("Scarica Excel", esporta_excel(df), f"Movimenti_{date.today():%Y%m%d}.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ==========================================================================
# Sezione: controllo incrociato con gli estratti
# ==========================================================================
def _riga_app(r) -> str:
    return f"{r['data']:%d/%m} {r['descrizione']} · {_euro(r['importo'])} ({r['metodo']})"


def sezione_controllo(df: pd.DataFrame) -> None:
    st.caption("Carica gli estratti scaricati dalla banca: **carta Fineco** (estratti mensili e movimenti del "
               "mese, .xlsx), **conto Fineco** (movimenti, .xlsx), **conto Mediobanca** (lista movimenti, .csv). "
               "Puoi caricarne tanti insieme. L'app li confronta con i movimenti già registrati (stesso importo, "
               "data entro una settimana) e ti mostra cosa manca. Giroconti tra i tuoi conti e saldo mensile della carta "
               "non vengono contati.")
    v = st.session_state.get("pc_v", 0)
    files = st.file_uploader("Estratti", type=["xlsx", "xls", "csv"], accept_multiple_files=True,
                             key=f"pc_files_{v}")
    if not files:
        return
    banca, ignoti = controllo.leggi_estratti(files)
    if ignoti:
        st.warning("File non riconosciuti: " + ", ".join(ignoti))
    if not banca:
        return
    ris = controllo.abbina(banca, df)
    if not ris["periodo"]:
        st.info("Negli estratti ci sono solo giroconti o movimenti annullati.")
        return
    ini, fin = ris["periodo"]
    fonti = sorted({m.fonte for m in banca})
    st.markdown(f"**{', '.join(fonti)}** · dal {ini:%d/%m/%Y} al {fin:%d/%m/%Y}")
    c = st.columns(4)
    c[0].metric("✅ Abbinati", len(ris["abbinati"]) + len(ris["differenze"]))
    c[1].metric("➕ Da aggiungere", len(ris["mancanti"]),
                _euro(sum(m.importo for m in ris["mancanti"])) if ris["mancanti"] else None, delta_color="off")
    c[2].metric("❓ Solo nell'app", len(ris["solo_app"]),
                _euro(ris["solo_app"]["importo"].sum()) if len(ris["solo_app"]) else None, delta_color="off")
    c[3].metric("⏭️ Non conteggiati", len(ris["esclusi"]), help="Giroconti, saldo della carta, addebiti stornati")

    if ris["mancanti"]:
        st.markdown("##### ➕ Negli estratti ma non nell'app")
        st.caption("Spunta quelli da aggiungere e controlla descrizione e categoria. Gli importi negativi sono "
                   "rimborsi/storni e vengono aggiunti come entrate.")
        cats = [x["nome"] for x in _categorie(False)]
        righe = []
        for m in ris["mancanti"]:
            cat = m.categoria or suggerisci_categoria(m.descrizione) or "Altro"
            if m.importo < 0 and cat not in ("Rendite finanziarie", "Stipendio", "Altre entrate"):
                cat = "Rimborsi"
            righe.append({"aggiungi": True, "data": m.data, "descrizione": m.descrizione or m.testo[:70].upper(),
                          "importo": round(abs(m.importo), 2), "metodo": m.metodo, "categoria": cat,
                          "da_banca": m.testo[:120]})
        tab = st.data_editor(pd.DataFrame(righe), hide_index=True, width="stretch", key=f"pc_tab_{v}",
                             disabled=["data", "da_banca"],
                             column_config={
                                 "aggiungi": st.column_config.CheckboxColumn("➕", width="small"),
                                 "data": st.column_config.DateColumn("Data", format="DD/MM/YYYY"),
                                 "descrizione": st.column_config.TextColumn("Descrizione", width="medium"),
                                 "importo": st.column_config.NumberColumn("Importo €", format="%.2f"),
                                 "metodo": st.column_config.SelectboxColumn(
                                     "Metodo", options=[x["nome"] for x in _metodi(False)] + ["Conto Mediobanca"]),
                                 "categoria": st.column_config.SelectboxColumn("Categoria", options=cats),
                                 "da_banca": st.column_config.TextColumn("Testo della banca", width="medium")})
        scelti = tab[tab["aggiungi"]]
        if st.button(f"➕ Aggiungi {len(scelti)} movimenti", type="primary", disabled=scelti.empty):
            db.backup(f"prima_controllo_{datetime.now():%Y%m%d_%H%M}.db")
            with db.connessione() as conn:
                for nome in set(scelti["metodo"]) - set(_ids("pat_metodi")):
                    conn.execute("INSERT OR IGNORE INTO pat_metodi (nome, tipo, ordine, attivo) VALUES (?,?,50,1)",
                                 (nome, "Conto" if nome.lower().startswith("conto") else "Altro"))
            da_importare = scelti.assign(note="Aggiunto dal controllo incrociato")[
                ["data", "descrizione", "importo", "metodo", "categoria", "note"]]
            n, saltati = importa_movimenti(da_importare, "controllo estratti")
            _flash(f"Aggiunti {n} movimenti.", "➕")
            st.session_state["pc_v"] = v + 1
            st.rerun()

    if ris["differenze"]:
        with st.expander(f"⚖️ Abbinati con una piccola differenza d'importo ({len(ris['differenze'])})",
                         expanded=True):
            st.caption("Di solito commissioni sui pagamenti in valuta o importi arrotondati. Se vuoi, correggi "
                       "l'importo dalla sezione 📋 Movimenti.")
            st.dataframe(pd.DataFrame([{"Data": m.data.strftime("%d/%m/%Y"), "Estratto": m.testo[:60],
                                        "Importo estratto": _euro(m.importo), "Nell'app": _riga_app(r),
                                        "Differenza": _euro(m.importo - r["importo"])}
                                       for m, r in ris["differenze"]]), hide_index=True, width="stretch")

    if len(ris["solo_app"]):
        with st.expander(f"❓ Nell'app ma non negli estratti ({len(ris['solo_app'])})", expanded=True):
            st.caption("Movimenti registrati con " + ", ".join(sorted(ris["metodi"])) +
                       " nel periodo, che negli estratti non trovo. Controlla importo, data o metodo di pagamento: "
                       "potrebbero essere stati pagati con un'altra carta o essere un errore di battitura.")
            vista = ris["solo_app"][["data", "descrizione", "importo", "metodo", "categoria"]].copy()
            vista["data"] = vista["data"].dt.strftime("%d/%m/%Y")
            vista["importo"] = vista["importo"].map(_euro)
            st.dataframe(vista, hide_index=True, width="stretch")

    with st.expander(f"✅ Abbinati ({len(ris['abbinati'])})"):
        st.dataframe(pd.DataFrame([{"Data": m.data.strftime("%d/%m/%Y"), "Estratto": m.testo[:60],
                                    "Importo": _euro(m.importo), "Nell'app": _riga_app(r)}
                                   for m, r in ris["abbinati"]]), hide_index=True, width="stretch")
    if ris["esclusi"]:
        with st.expander(f"⏭️ Non conteggiati ({len(ris['esclusi'])})"):
            st.dataframe(pd.DataFrame([{"Data": m.data.strftime("%d/%m/%Y"), "Estratto": m.testo[:70],
                                        "Importo": _euro(m.importo), "Motivo": m.escluso}
                                       for m in ris["esclusi"]]), hide_index=True, width="stretch")


# ==========================================================================
# Contesto per l'Assistente AI
# ==========================================================================
def contesto_ai() -> str:
    try:
        df = movimenti_df()
    except Exception:
        return ""
    righe = ["# GESTIONE PATRIMONIALE E SPESE", patrimonio.contesto_ai()]
    if df.empty:
        return "\n".join(righe)
    righe += ["## Spese annue (correnti + tasse)"]
    for _, r in spese_annue(df).iterrows():
        righe.append(f"{int(r['Anno'])}: totale {_euro(r['Totale'])}, media mensile {_euro(r['Media mese'])} "
                     f"({int(r['Mesi'])} mesi)")
    anno = date.today().year
    d = df[(df["anno"] == anno) & (df["tipo"] != "Entrata")]
    righe.append(f"## {anno} per categoria")
    for cat, v in d.groupby("categoria")["importo"].sum().sort_values(ascending=False).items():
        righe.append(f"{cat}: {_euro(v)}")
    righe.append("## Ultimi 40 movimenti")
    for r in df.head(40).itertuples():
        righe.append(f"{r.data:%d/%m/%Y} {r.descrizione} {_euro(r.importo)} [{r.categoria}, {r.metodo}]")
    return "\n".join(righe)


# ==========================================================================
# Entry point
# ==========================================================================
SEZIONI = ["➕ Nuovo movimento", "📋 Movimenti", "📊 Riepilogo mensile", "📈 Spese annue",
           "🏦 Patrimonio", "🔍 Controllo estratti", "⚙️ Categorie e metodi", "📥 Importa / Esporta"]


def render():
    with db.connessione() as conn:  # crea le tabelle anche se l'app non è stata riavviata
        init_db(conn)
    _mostra_flash()
    st.title("💼 Gestione Patrimoniale e Spese")
    df = movimenti_df()
    if not df.empty:
        _kpi(df)
    sezione = st.radio("Sezione", SEZIONI, horizontal=True, key="pat_sezione", label_visibility="collapsed")
    st.divider()
    if sezione == SEZIONI[0]:
        sezione_nuovo()
    elif sezione == SEZIONI[1]:
        sezione_movimenti(df)
    elif sezione == SEZIONI[2]:
        sezione_riepilogo(df)
    elif sezione == SEZIONI[3]:
        sezione_annue(df)
    elif sezione == SEZIONI[4]:
        patrimonio.sezione_patrimonio()
    elif sezione == SEZIONI[5]:
        sezione_controllo(df)
    elif sezione == SEZIONI[6]:
        sezione_impostazioni()
    else:
        sezione_import_export(df)
