"""
Modulo - Viaggi
===============
- Planner annuale a griglia (come il tuo file Excel), con import del planner Excel ed export.
- Scheda di ogni viaggio: dati, hotel, archivio documenti e prenotazioni, report spese, coperture assicurative.
- Report spese: propone le spese della sezione Spese e Gestione Patrimoniale nel periodo del viaggio e permette di
  aggiungere quelle fuori periodo (voli e hotel prenotati prima). Export in Excel, anche con la valuta locale.
"""
from __future__ import annotations

import calendar
import html
import re
from datetime import date, timedelta

import altair as alt
import pandas as pd
import streamlit as st

import database as db

from . import _vg_excel as xl

MODULE_INFO = {
    "titolo": "Viaggi",
    "icona": "✈️",
    "ordine": 60,                      # dopo l'Inbox da mobile, prima della Cantina Vini
    "categorie_documenti": ["Viaggi"],
}

SCHEMA = """
CREATE TABLE IF NOT EXISTS vg_viaggi (
    id           INTEGER PRIMARY KEY AUTOINCREMENT,
    nome         TEXT NOT NULL,
    destinazione TEXT,
    inizio       TEXT NOT NULL,
    fine         TEXT NOT NULL,
    tipo         TEXT DEFAULT 'Viaggio',
    persone      INTEGER DEFAULT 1,
    valuta       TEXT,
    note         TEXT,
    creato       TEXT DEFAULT (datetime('now','localtime'))
);
CREATE TABLE IF NOT EXISTS vg_hotel (
    id         INTEGER PRIMARY KEY AUTOINCREMENT,
    viaggio_id INTEGER NOT NULL REFERENCES vg_viaggi(id) ON DELETE CASCADE,
    nome       TEXT,
    luogo      TEXT,
    check_in   TEXT,
    check_out  TEXT,
    prezzo     REAL,
    conferma   TEXT,
    indirizzo  TEXT,
    note       TEXT
);
CREATE TABLE IF NOT EXISTS vg_documenti (
    id         INTEGER PRIMARY KEY AUTOINCREMENT,
    viaggio_id INTEGER NOT NULL REFERENCES vg_viaggi(id) ON DELETE CASCADE,
    nome       TEXT,
    tipo       TEXT,
    percorso   TEXT,
    caricato   TEXT DEFAULT (datetime('now','localtime'))
);
CREATE TABLE IF NOT EXISTS vg_spese (
    id             INTEGER PRIMARY KEY AUTOINCREMENT,
    viaggio_id     INTEGER NOT NULL REFERENCES vg_viaggi(id) ON DELETE CASCADE,
    movimento_id   INTEGER,              -- spesa presa dalla sezione Spese (NULL se inserita qui)
    data           TEXT NOT NULL,
    descrizione    TEXT,
    categoria      TEXT,
    importo        REAL NOT NULL,        -- in euro, positivo
    valuta         TEXT,
    importo_valuta REAL,
    metodo         TEXT,
    note           TEXT
);
CREATE INDEX IF NOT EXISTS idx_vg_spese_mov ON vg_spese(movimento_id);
"""

TIPI = ["Viaggio", "Evento"]
NAN = float("nan")
GENERI = ["🏖️ Mare", "🏔️ Montagna", "🏛️ Città", "🌿 Natura e tour", "🍷 Enogastronomia", "🎉 Evento", "📦 Altro"]
TIPI_DOC = ["Volo", "Hotel", "Treno / traghetto", "Auto", "Attività e biglietti", "Assicurazione", "Altro"]
CATEGORIE = ["✈️ Voli e trasporti", "🏨 Alloggio", "🍽️ Ristoranti e bar", "🚕 Spostamenti locali",
             "🎟️ Visite e attività", "🛍️ Shopping", "💶 Contanti", "📦 Altro"]
PAROLE = [  # (categoria, parole chiave nella descrizione)
    ("💶 Contanti", r"prelievo|atm|bancomat|commissioni prelievo"),
    ("🍽️ Ristoranti e bar", r"restaurant|ristorant|taverna|taverne|trattoria|osteria|pizzeria|cafe|café|bar\b|"
                           r"lokantas|bistro|brasserie|subway|mcdonald|cocktail|gelat|pub\b"),
    ("🏨 Alloggio", r"hotel|booking|airbnb|notti|b&b|resort|suites?|apartment|residence|moxy|regie|régie"),
    ("✈️ Voli e trasporti", r"airline|airways|easyjet|ryanair|wizz|aegean|volotea|vueling|lufthansa|\bita\b|"
                           r"turkish|volo|flight|trenitalia|italo|treno|seajets|traghett|ferry|blue star|parking|"
                           r"parcheggio|fast track"),
    ("🚕 Spostamenti locali", r"taxi|bitaksi|uber|bolt|transfe|autobus|bus\b|metro|noleggio|rent|discovercars|"
                             r"rifornimento|carburante|benzina|eko\b|shell|esso"),
    ("🎟️ Visite e attività", r"museo|museum|palazzo|palace|tour|show|ticket|biglietti|spa\b|massaggio|lettino|"
                            r"ombrellone|escursion|cisterna|gym|palestra|parco"),
    ("🛍️ Shopping", r"market|shop|store|souvenir|duty free|supermarket"),
]
CAT_SPESE_ESCLUSE = {"Casa e utenze", "Abbonamenti e digitale"}   # non proposte come spese del viaggio
CARTELLA = db.ARCHIVIO_DIR / "viaggi"
GIORNI_LUNGHI = ["lunedì", "martedì", "mercoledì", "giovedì", "venerdì", "sabato", "domenica"]


def init_db(conn):
    conn.executescript(SCHEMA)
    colonne = {r[1] for r in conn.execute("PRAGMA table_info(vg_viaggi)")}
    if "genere" not in colonne:
        conn.execute("ALTER TABLE vg_viaggi ADD COLUMN genere TEXT")


# --------------------------------------------------------------------------
# Dati
# --------------------------------------------------------------------------
def _d(x) -> date | None:
    try:
        return date.fromisoformat(str(x)[:10]) if x else None
    except ValueError:
        return None


def _it(d) -> str:
    d = _d(d) if not isinstance(d, date) else d
    return d.strftime("%d/%m/%Y") if d else "—"


def _euro(x) -> str:
    if x is None or pd.isna(x):
        return "—"
    return f"{x:,.2f} €".replace(",", "X").replace(".", ",").replace("X", ".")


def viaggi(anno: int | None = None) -> list[dict]:
    righe = db.leggi("""SELECT v.*, (SELECT COALESCE(SUM(importo), 0) FROM vg_spese s WHERE s.viaggio_id = v.id) AS spese,
                               (SELECT COUNT(*) FROM vg_spese s WHERE s.viaggio_id = v.id) AS n_spese,
                               (SELECT COUNT(*) FROM vg_documenti d WHERE d.viaggio_id = v.id) AS n_doc,
                               (SELECT COUNT(*) FROM vg_hotel h WHERE h.viaggio_id = v.id) AS n_hotel
                        FROM vg_viaggi v ORDER BY v.inizio""")
    for r in righe:
        r["inizio_d"], r["fine_d"] = _d(r["inizio"]), _d(r["fine"])
    if anno:
        righe = [r for r in righe if r["inizio_d"].year <= anno <= r["fine_d"].year]
    return righe


def viaggio(vid: int) -> dict | None:
    r = db.leggi("SELECT * FROM vg_viaggi WHERE id = ?", (vid,))
    if not r:
        return None
    r[0]["inizio_d"], r[0]["fine_d"] = _d(r[0]["inizio"]), _d(r[0]["fine"])
    return r[0]


def salva_viaggio(dati: dict, vid: int | None = None) -> int:
    campi = ["nome", "destinazione", "inizio", "fine", "tipo", "persone", "valuta", "note", "genere"]
    valori = [dati.get(c) for c in campi]
    if vid:
        db.esegui(f"UPDATE vg_viaggi SET {', '.join(c + ' = ?' for c in campi)} WHERE id = ?", (*valori, vid))
        return vid
    with db.connessione() as conn:
        return conn.execute(f"INSERT INTO vg_viaggi ({', '.join(campi)}) VALUES ({', '.join('?' * len(campi))})",
                            valori).lastrowid


def elimina_viaggio(vid: int) -> None:
    for d in db.leggi("SELECT percorso FROM vg_documenti WHERE viaggio_id = ?", (vid,)):
        _cancella_file(d["percorso"])
    for t in ("vg_spese", "vg_hotel", "vg_documenti"):
        db.esegui(f"DELETE FROM {t} WHERE viaggio_id = ?", (vid,))
    db.esegui("DELETE FROM vg_viaggi WHERE id = ?", (vid,))


def _cancella_file(percorso: str) -> None:
    try:
        db.percorso_assoluto(percorso).unlink()
    except OSError:
        pass


def categoria_di(descrizione: str, categoria_spese: str | None = None) -> str:
    t = (descrizione or "").lower()
    for cat, regex in PAROLE:
        if re.search(regex, t):
            return cat
    if categoria_spese == "Ristoranti e bar":
        return "🍽️ Ristoranti e bar"
    return "📦 Altro"


VALUTE = ["USD", "GBP", "CHF", "TRY", "HUF", "CZK", "PLN", "DKK", "SEK", "NOK", "RON", "JPY", "AUD", "CAD",
          "NZD", "THB", "MXN", "BRL", "ZAR", "CNY", "HKD", "SGD", "INR"]   # valute con cambio ufficiale BCE


def tasso(valuta: str, giorno: date) -> float | None:
    """Stesso cambio della sezione Spese e Gestione Patrimoniale: BCE del giorno (unità di valuta per 1 €)."""
    if not valuta or valuta == "EUR":
        return 1.0
    try:
        from . import _pat_patrimonio as patrimonio
        return patrimonio.tasso_del_giorno(valuta, giorno)
    except Exception:
        return None


def in_euro(importo_valuta: float, valuta: str, giorno: date) -> tuple[float | None, float | None]:
    if not valuta or valuta == "EUR":
        return round(float(importo_valuta or 0), 2), None
    c = tasso(valuta, giorno)
    return (round(float(importo_valuta or 0) / c, 2), c) if c else (None, None)


def _tab_esiste(nome: str) -> bool:
    return bool(db.leggi_valore("SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (nome,)))


def movimenti_spesa(dal: date, al: date) -> pd.DataFrame:
    """Uscite della sezione Spese tra due date, con l'eventuale parte rimborsata da altri."""
    if not _tab_esiste("pat_movimenti"):
        return pd.DataFrame()
    df = db.leggi_df("""SELECT m.id, m.data, m.descrizione, m.importo, c.nome AS categoria, c.tipo,
                               me.nome AS metodo, m.banca, m.valuta, m.importo_valuta
                        FROM pat_movimenti m
                        LEFT JOIN pat_categorie c ON c.id = m.categoria_id
                        LEFT JOIN pat_metodi me ON me.id = m.metodo_id
                        WHERE m.data BETWEEN ? AND ? AND m.importo > 0
                          AND COALESCE(c.tipo, 'Spesa corrente') IN ('Spesa corrente', 'Assicurazione')
                        ORDER BY m.data, m.id""", (dal.isoformat(), al.isoformat()))
    if df.empty:
        return df
    if _tab_esiste("pat_rimborsi"):
        rimb = db.leggi_df("SELECT spesa_id, SUM(importo) AS rimborsato FROM pat_rimborsi GROUP BY spesa_id")
        df = df.merge(rimb, left_on="id", right_on="spesa_id", how="left").drop(columns="spesa_id")
    else:
        df["rimborsato"] = 0.0
    df["rimborsato"] = df["rimborsato"].fillna(0.0)
    usati = db.leggi_df("SELECT movimento_id, viaggio_id FROM vg_spese WHERE movimento_id IS NOT NULL")
    df = df.merge(usati, left_on="id", right_on="movimento_id", how="left").drop(columns="movimento_id")
    df["data"] = pd.to_datetime(df["data"]).dt.date
    return df


def _metodo(r) -> str:
    """Come nei tuoi file: FINECO, K&H, WISE, MEDIOBANCA, AMEX… (la banca da cui è uscito il denaro)."""
    testo = " ".join(x for x in (r.get("banca"), r.get("metodo")) if isinstance(x, str)).upper()
    for chiave, nome in (("MEDIOBANCA", "MEDIOBANCA"), ("K&H", "K&H"), ("WISE", "WISE"), ("AMEX", "AMEX"),
                         ("AMERICAN", "AMEX"), ("FINECO", "FINECO"), ("SDD", "FINECO"), ("BONIFICO", "FINECO"), ("CONTANT", "CONTANTI")):
        if chiave in testo:
            return nome
    return str(r.get("metodo") or "").upper()


def aggiungi_spese(vid: int, righe: list[dict]) -> int:
    with db.connessione() as conn:
        for r in righe:
            conn.execute("""INSERT INTO vg_spese (viaggio_id, movimento_id, data, descrizione, categoria, importo,
                                                  valuta, importo_valuta, metodo, note)
                            VALUES (?,?,?,?,?,?,?,?,?,?)""",
                         (vid, r.get("movimento_id"), str(r["data"])[:10], r.get("descrizione"), r.get("categoria"),
                          round(float(r["importo"]), 2), r.get("valuta") or None,
                          r.get("importo_valuta") if r.get("valuta") else None, r.get("metodo") or None,
                          r.get("note") or None))
    return len(righe)


def spese_viaggio(vid: int) -> pd.DataFrame:
    df = db.leggi_df("SELECT * FROM vg_spese WHERE viaggio_id = ? ORDER BY data, id", (vid,))
    if not df.empty:
        df["data"] = pd.to_datetime(df["data"]).dt.date
    return df


# --------------------------------------------------------------------------
# Planner
# --------------------------------------------------------------------------
def _colore(v: dict) -> str:
    return "#" + xl.VIAGGIO                      # stesso colore per viaggi ed eventi, come nel tuo planner


def planner_html(anno: int, elenco: list[dict]) -> str:
    oggi = date.today()
    per_giorno: dict[date, dict] = {}
    for v in elenco:
        d = v["inizio_d"]
        while d <= v["fine_d"]:
            per_giorno.setdefault(d, v)
            d += timedelta(days=1)
    testa = "".join(f"<th colspan='2'>{m.capitalize()}</th>" for m in xl.MESI)
    colonne = "<colgroup>" + "<col class='pl-cg'><col>" * 12 + "</colgroup>"
    righe = ""
    saltare: set[tuple[int, int]] = set()          # celle coperte da un rowspan
    for g in range(1, 32):
        riga = ""
        for m in range(1, 13):
            if g > calendar.monthrange(anno, m)[1]:
                riga += "<td class='pl-vuota'></td><td class='pl-vuota'></td>"
                continue
            d = date(anno, m, g)
            fondo = "#FFF8D5" if d.weekday() == 5 else "#CFE8C9" if d.weekday() == 6 else "#fff"
            oggi_cls = " pl-oggi" if d == oggi else ""
            riga += f"<td class='pl-g{oggi_cls}' style='background:{fondo}'>{g} {xl.GIORNI[d.weekday()]}</td>"
            if (g, m) in saltare:
                continue
            v = per_giorno.get(d)
            if not v:
                riga += f"<td class='pl-e' style='background:{fondo}'></td>"
                continue
            fine_blocco = min(v["fine_d"], date(anno, m, calendar.monthrange(anno, m)[1]))
            n = (fine_blocco - d).days + 1
            for k in range(1, n):
                saltare.add((g + k, m))
            titolo = html.escape(f"{v['nome']} · {_it(v['inizio_d'])} – {_it(v['fine_d'])}")
            riga += (f"<td class='pl-e pl-v' rowspan='{n}' data-vid='{v['id']}' style='background:{_colore(v)}' "
                     f"title='{titolo} · clicca per aprire'>"
                     f"{html.escape(v['nome'])}</td>")
        righe += f"<tr>{riga}</tr>"
    return f"""<style>
      .pl-wrap {{ overflow-x:auto }}
      .pl {{ border-collapse:collapse; font-size:.72rem; width:100%; min-width:1200px; font-family:"Source Sans Pro",
             "Source Sans 3", sans-serif; table-layout:fixed }}
      .pl th {{ background:#1b2440; color:#fff; font-weight:600; padding:.3rem; border:1px solid #fff }}
      .pl td {{ border:1px solid #e3e3e3; padding:0 .25rem; height:1.35rem }}
      .pl-cg {{ width:2.15rem }}
      .pl-g {{ color:#666; white-space:nowrap; font-size:.62rem; padding:0 .15rem !important; overflow:hidden }}
      .pl-v {{ text-align:center; vertical-align:middle; font-weight:700; color:#1b2440; text-transform:uppercase;
               line-height:1.1; font-size:.68rem; overflow-wrap:break-word; hyphens:auto; padding:.1rem }}
      .pl-vuota {{ background:#f4f4f4 }}
      .pl-v {{ cursor:pointer }}
      .pl-v:hover {{ filter:brightness(.92); box-shadow: inset 0 0 0 2px #1b2440 }}
      .pl-oggi {{ outline:2px solid #7B1E3A; outline-offset:-2px; font-weight:700; color:#7B1E3A }}
    </style><div class='pl-wrap'><table class='pl'>{colonne}<tr>{testa}</tr>{righe}</table></div>"""


# --------------------------------------------------------------------------
# Interfaccia: planner
# --------------------------------------------------------------------------
_JS_PLANNER = """
export default function(component) {
    const { data, setTriggerValue, parentElement } = component;
    let box = parentElement.querySelector('.pl-box');
    if (!box) { box = document.createElement('div'); box.className = 'pl-box'; parentElement.appendChild(box); }
    box.innerHTML = data;
    box.querySelectorAll('td[data-vid]').forEach((cella) => {
        cella.onclick = () => setTriggerValue('aperto', cella.getAttribute('data-vid'));
    });
}
"""
_planner_cliccabile = st.components.v2.component("vg_planner", js=_JS_PLANNER)

def _apri(vid: int) -> None:
    st.session_state["vg_vai"] = vid            # applicato all'inizio del prossimo giro (prima dei widget)


def _testo(x) -> str:
    return x.strip() if isinstance(x, str) else ""


def _modulo_viaggio(v: dict | None, chiave: str) -> dict | None:
    """Campi del viaggio. Ritorna i dati quando l'utente salva."""
    v = v or {}
    c1, c2, c3, c4 = st.columns([2.2, 2, 1.2, 1.2])
    nome = c1.text_input("Nome *", v.get("nome") or "", key=f"{chiave}_nome", placeholder="es. Sifnos")
    dest = c2.text_input("Destinazione", v.get("destinazione") or "", key=f"{chiave}_dest",
                         placeholder="es. Grecia - Cicladi")
    inizio = c3.date_input("Dal *", v.get("inizio_d") or None, format="DD/MM/YYYY", key=f"{chiave}_ini")
    fine = c4.date_input("Al *", v.get("fine_d") or inizio, format="DD/MM/YYYY", key=f"{chiave}_fin",
                         min_value=inizio)
    c1, c0, c2, c3, c4 = st.columns([1.1, 1.6, 0.9, 1.1, 2.6])
    tipo = c1.selectbox("Tipo", TIPI, index=TIPI.index(v.get("tipo") or "Viaggio"), key=f"{chiave}_tipo")
    genere = c0.selectbox("Genere", GENERI, index=GENERI.index(v["genere"]) if v.get("genere") in GENERI else None,
                          key=f"{chiave}_gen", placeholder="Scegli…", help="Serve per i confronti tra anni.")
    persone = c2.number_input("Persone", min_value=1, max_value=20, value=int(v.get("persone") or 1),
                              key=f"{chiave}_pers", help="Serve per calcolare la spesa a persona.")
    valuta = c3.text_input("Valuta locale", v.get("valuta") or "", key=f"{chiave}_val", max_chars=3,
                           placeholder="es. TRY", help="Se nel paese si paga in un'altra valuta (codice a 3 lettere).")
    note = c4.text_input("Note", v.get("note") or "", key=f"{chiave}_note")
    if st.button("💾 Salva", type="primary", key=f"{chiave}_salva", disabled=not (nome.strip() and inizio and fine)):
        return dict(nome=nome.strip(), destinazione=dest.strip() or None, inizio=inizio.isoformat(),
                    fine=max(fine, inizio).isoformat(), tipo=tipo, persone=int(persone),
                    valuta=valuta.strip().upper() or None, note=note.strip() or None, genere=genere)
    return None


def sezione_planner():
    tutti = viaggi()
    anni = sorted({r["inizio_d"].year for r in tutti} | {date.today().year, date.today().year + 1})
    c1, c2 = st.columns([1, 4])
    anno = c1.selectbox("Anno", anni, index=anni.index(date.today().year), key="vg_anno")
    elenco = [r for r in tutti if r["inizio_d"].year <= anno <= r["fine_d"].year]

    prossimo = next((r for r in tutti if r["fine_d"] >= date.today() and r["tipo"] == "Viaggio"), None)
    if prossimo:
        g = (prossimo["inizio_d"] - date.today()).days
        testo = (f"sei in viaggio: **{prossimo['nome']}** fino al {_it(prossimo['fine_d'])}" if g <= 0 else
                 f"prossimo viaggio: **{prossimo['nome']}** tra **{g} giorn{'o' if g == 1 else 'i'}** "
                 f"({_it(prossimo['inizio_d'])})")
        c2.info("🧳 " + testo[0].upper() + testo[1:])

    with st.expander("➕ Nuovo viaggio o evento"):
        dati = _modulo_viaggio(None, f"vg_nuovo_{st.session_state.get('vg_nv', 0)}")
        if dati:
            vid = salva_viaggio(dati)
            st.session_state["vg_nv"] = st.session_state.get("vg_nv", 0) + 1
            st.session_state["vg_flash"] = f"«{dati['nome']}» aggiunto al planner."
            _apri(vid)
            st.rerun()

    clic = _planner_cliccabile(data=planner_html(anno, elenco), key=f"vg_planner_{anno}",
                               on_aperto_change=lambda: None)
    if clic and clic.get("aperto"):
        _apri(int(clic["aperto"]))
        st.rerun()

    viaggi_anno = [r for r in elenco if r["tipo"] == "Viaggio"]
    if elenco:
        giorni = sum((min(r["fine_d"], date(anno, 12, 31)) - max(r["inizio_d"], date(anno, 1, 1))).days + 1
                     for r in viaggi_anno)
        c1, c2, c3 = st.columns(3)
        c1.metric("Viaggi", len(viaggi_anno))
        c2.metric("Giorni in viaggio", giorni)
        c3.metric("Spese registrate", _euro(sum(r["spese"] for r in elenco)))
        st.markdown("**Elenco dell'anno** · apri una scheda per hotel, documenti e spese")
        for r in elenco:
            notti = (r["fine_d"] - r["inizio_d"]).days
            c1, c2, c3, c4 = st.columns([3.2, 2.2, 2.6, 1.2], vertical_alignment="center")
            c1.markdown(f"<span style='display:inline-block;width:.8rem;height:.8rem;border-radius:3px;"
                        f"background:{_colore(r)};margin-right:.4rem'></span>**{html.escape(r['nome'])}**"
                        + (" · evento" if r["tipo"] == "Evento" else ""), unsafe_allow_html=True)
            c2.caption(f"{_it(r['inizio_d'])} – {_it(r['fine_d'])}"
                       + (f" · {notti} nott{'e' if notti == 1 else 'i'}" if notti else ""))
            dett = [f"💶 {_euro(r['spese'])}" if r["n_spese"] else "",
                    f"🏨 {r['n_hotel']}" if r["n_hotel"] else "", f"📎 {r['n_doc']}" if r["n_doc"] else ""]
            c3.caption("  ·  ".join(x for x in dett if x) or "—")
            c4.button("Apri", key=f"vg_apri_{r['id']}", on_click=_apri, args=(r["id"],))
    else:
        st.caption("Nessun viaggio in questo anno: aggiungilo da **➕ Nuovo viaggio** o importa il tuo planner Excel.")

    c1, c2 = st.columns(2)
    if elenco:
        c1.download_button(f"⬇️ Scarica il planner {anno} in Excel",
                           xl.scrivi_planner(anno, [dict(id=r["id"], nome=r["nome"], inizio=r["inizio_d"],
                                                         fine=r["fine_d"],
                                                         colore=_colore(r)[1:]) for r in elenco]),
                           file_name=f"Planner_{anno}.xlsx", key="vg_dl_planner")
    with st.expander("📥 Importa un planner Excel"):
        _importa_planner()


def _titolo(nome: str) -> str:
    """MADONNA DI CAMPIGLIO -> Madonna di Campiglio"""
    piccole = {"di", "da", "del", "della", "dei", "e", "in", "a", "al", "alla", "sul", "sulla", "con"}
    parole = nome.lower().split()
    return " ".join(p if i and p in piccole else p[:1].upper() + p[1:] for i, p in enumerate(parole))


def _importa_planner():
    st.caption("Carica un planner nel formato del tuo file (12 mesi affiancati, un viaggio = celle unite "
               "nella colonna del mese). I viaggi già presenti con lo stesso nome e data di inizio vengono saltati.")
    v = st.session_state.get("vg_impv", 0)
    f = st.file_uploader("Planner (.xlsx)", type=["xlsx"], key=f"vg_imp_{v}")
    if not f:
        return
    try:
        anno, eventi = xl.leggi_planner(f.getvalue())
    except Exception as e:                      # file in un formato diverso
        st.error(f"Non riesco a leggere il planner: {e}")
        return
    esistenti = {(r["nome"].lower(), r["inizio"]) for r in viaggi()}
    df = pd.DataFrame([{"Importa": (e["nome"].lower(), e["inizio"].isoformat()) not in esistenti,
                        "Nome": _titolo(e["nome"]) if e["nome"].isupper() else e["nome"],
                        "Dal": e["inizio"], "Al": e["fine"],
                        "Tipo": "Evento" if re.search(r"matrimonio|battesimo|festa|compleanno|laurea", e["nome"], re.I)
                        else "Viaggio"} for e in eventi])
    st.markdown(f"Ho trovato **{len(df)}** voci nel planner **{anno}**. Controlla nomi e tipo, poi importa.")
    ed = st.data_editor(df, hide_index=True, width="stretch", key=f"vg_imp_ed_{v}",
                        column_config={"Dal": st.column_config.DateColumn(format="DD/MM/YYYY"),
                                       "Al": st.column_config.DateColumn(format="DD/MM/YYYY"),
                                       "Tipo": st.column_config.SelectboxColumn(options=TIPI)})
    scelti = ed[ed["Importa"]]
    if st.button(f"📥 Importa {len(scelti)} voci", type="primary", disabled=scelti.empty, key=f"vg_imp_ok_{v}"):
        for _, r in scelti.iterrows():
            salva_viaggio(dict(nome=r["Nome"], inizio=r["Dal"].isoformat(), fine=r["Al"].isoformat(),
                               tipo=r["Tipo"], persone=1, genere="🎉 Evento" if r["Tipo"] == "Evento" else None))
        st.session_state["vg_impv"] = v + 1
        st.session_state["vg_flash"] = f"Importate {len(scelti)} voci nel planner."
        st.rerun()


# --------------------------------------------------------------------------
# Interfaccia: scheda viaggio
# --------------------------------------------------------------------------
def sezione_scheda():
    tutti = viaggi()
    if not tutti:
        st.info("Nessun viaggio ancora: aggiungilo dal **🗓️ Planner**.")
        return
    ids = [r["id"] for r in tutti]
    if st.session_state.get("vg_sel") not in ids:
        oggi = date.today()
        st.session_state["vg_sel"] = next((r["id"] for r in tutti if r["fine_d"] >= oggi), ids[-1])
    etichette = {r["id"]: f"{r['nome']}  ·  {_it(r['inizio_d'])} – {_it(r['fine_d'])}" for r in tutti}
    vid = st.selectbox("Viaggio", ids, format_func=etichette.get, key="vg_sel")
    v = viaggio(vid)
    notti = (v["fine_d"] - v["inizio_d"]).days
    st.caption(" · ".join(x for x in (v.get("destinazione") or "", f"{notti} nott{'e' if notti == 1 else 'i'}"
                                       if notti else "in giornata", f"{v['persone']} persone" if v["persone"] > 1
                                       else "", f"valuta {v['valuta']}" if v.get("valuta") else "") if x))
    t_sp, t_ho, t_do, t_co, t_da = st.tabs(["💶 Spese", "🏨 Hotel", "📎 Documenti", "🛡️ Coperture e carte", "📝 Dati"])
    with t_sp:
        _tab_spese(v)
    with t_ho:
        _tab_hotel(v)
    with t_do:
        _tab_documenti(v)
    with t_co:
        _tab_coperture(v)
    with t_da:
        dati = _modulo_viaggio(v, f"vg_mod_{vid}")
        if dati:
            salva_viaggio(dati, vid)
            st.session_state["vg_flash"] = "Dati del viaggio aggiornati."
            st.rerun()
        with st.popover("🗑️ Elimina viaggio"):
            st.write("Verranno eliminati il viaggio, i suoi hotel, i documenti caricati e il report spese. "
                     "Le spese nella sezione Spese e Gestione Patrimoniale **non** vengono toccate.")
            if st.button("Elimina definitivamente", type="primary", key=f"vg_del_{vid}"):
                elimina_viaggio(vid)
                st.session_state.pop("vg_sel", None)
                st.session_state["vg_flash"] = "Viaggio eliminato."
                st.rerun()


# ---- Spese ---------------------------------------------------------------
def _tab_spese(v: dict):
    vid = v["id"]
    ver = st.session_state.get(f"vg_spv_{vid}", 0)
    df = spese_viaggio(vid)
    if not df.empty:
        tot = df["importo"].sum()
        notti = max((v["fine_d"] - v["inizio_d"]).days, 1)
        c = st.columns(4 if v["persone"] > 1 else 3)
        c[0].metric("Totale", _euro(tot))
        c[1].metric("Al giorno", _euro(tot / ((v["fine_d"] - v["inizio_d"]).days + 1)))
        c[2].metric("Per notte", _euro(tot / notti))
        if v["persone"] > 1:
            c[3].metric(f"A persona ({v['persone']})", _euro(tot / v["persone"]))
        per_cat = df.groupby(df["categoria"].fillna("📦 Altro"))["importo"].sum().sort_values(ascending=False)
        st.altair_chart(
            alt.Chart(per_cat.reset_index()).mark_bar(cornerRadiusEnd=3, color="#7B1E3A").encode(
                x=alt.X("importo:Q", title=None, axis=alt.Axis(format=",.0f")),
                y=alt.Y("categoria:N", sort="-x", title=None),
                tooltip=[alt.Tooltip("categoria:N", title="Categoria"),
                         alt.Tooltip("importo:Q", title="€", format=",.2f")]).properties(
                height=28 * len(per_cat) + 10), width="stretch")

        vista = df[["id", "data", "descrizione", "categoria", "importo", "valuta", "importo_valuta", "metodo",
                    "note"]].copy()
        vista["collegata"] = df["movimento_id"].notna().map({True: "🔗", False: "✍️"})
        vista.insert(0, "🗑️", False)
        st.markdown("**Spese del viaggio** · 🔗 presa dalla sezione Spese · ✍️ inserita qui")
        ed = st.data_editor(
            vista, hide_index=True, width="stretch", key=f"vg_sped_{vid}_{ver}",
            disabled=["id", "collegata"],
            column_order=["🗑️", "collegata", "data", "descrizione", "categoria", "importo", "valuta",
                          "importo_valuta", "metodo", "note"],
            column_config={"collegata": st.column_config.TextColumn("", width=30),
                           "data": st.column_config.DateColumn("Data", format="DD/MM/YYYY"),
                           "descrizione": st.column_config.TextColumn("Descrizione", width="large"),
                           "categoria": st.column_config.SelectboxColumn("Categoria", options=CATEGORIE),
                           "importo": st.column_config.NumberColumn("€", format="%.2f"),
                           "valuta": st.column_config.TextColumn("Valuta", max_chars=3, width=60),
                           "importo_valuta": st.column_config.NumberColumn("In valuta", format="%.2f"),
                           "metodo": st.column_config.TextColumn("Pagamento"),
                           "note": st.column_config.TextColumn("Note", width="medium")})
        cambiate = not ed.drop(columns=["🗑️"]).equals(vista.drop(columns=["🗑️"]))
        da_togliere = ed[ed["🗑️"]]["id"].tolist()
        c1, c2 = st.columns([1, 1])
        etichetta = " · ".join(x for x in ("💾 Salva le modifiche" if cambiate else "",
                                            f"🗑️ Togli {len(da_togliere)} dal report" if da_togliere else "") if x)
        if c1.button(etichetta or "💾 Salva", disabled=not (cambiate or da_togliere),
                     key=f"vg_spsalva_{vid}_{ver}"):
            prima = vista.set_index("id")
            manuali = set(df.loc[df["movimento_id"].isna(), "id"])
            ricalcolate = 0
            with db.connessione() as conn:
                for _, r in ed.iterrows():
                    if r["🗑️"]:
                        conn.execute("DELETE FROM vg_spese WHERE id = ?", (int(r["id"]),))
                        continue
                    p = prima.loc[r["id"]]
                    val = _testo(r["valuta"]).upper()
                    if (r["id"] in manuali and val not in ("", "EUR") and pd.notna(r["importo_valuta"])
                            and (val != _testo(p["valuta"]).upper() or r["importo_valuta"] != p["importo_valuta"]
                                 or r["data"] != p["data"])):
                        eur, _c = in_euro(r["importo_valuta"], val, r["data"])   # stesso cambio BCE della sezione Spese
                        if eur is not None:
                            r["importo"] = eur
                            ricalcolate += 1
                    conn.execute("""UPDATE vg_spese SET data=?, descrizione=?, categoria=?, importo=?, valuta=?,
                                    importo_valuta=?, metodo=?, note=? WHERE id=?""",
                                 (str(r["data"])[:10], r["descrizione"], r["categoria"], float(r["importo"] or 0),
                                  _testo(r["valuta"]).upper() or None,
                                  None if pd.isna(r["importo_valuta"]) else float(r["importo_valuta"]),
                                  _testo(r["metodo"]) or None, _testo(r["note"]) or None, int(r["id"])))
            st.session_state[f"vg_spv_{vid}"] = ver + 1
            if ricalcolate:
                st.session_state["vg_flash"] = f"Importo in euro ricalcolato al cambio BCE per {ricalcolate} spese."
            st.rerun()
        c2.caption("Togliere una spesa dal report non la cancella dalla sezione Spese. Se cambi l'importo in "
                   "valuta di una spesa ✍️, l'importo in euro si ricalcola al cambio BCE del giorno.")
        righe = [dict(r) for _, r in df.iterrows()]
        riep = [(k, float(x)) for k, x in per_cat.items()]
        st.download_button("⬇️ Esporta il report in Excel",
                           xl.scrivi_spese(f"Spese {v['nome']} · {_it(v['inizio_d'])} – {_it(v['fine_d'])}",
                                           righe, riep, v["persone"]),
                           file_name=f"Spese_{re.sub(r'[^A-Za-z0-9]+', '_', v['nome']).strip('_')}.xlsx",
                           type="primary", key=f"vg_spdl_{vid}")
    else:
        st.info("Il report è vuoto: aggiungi le spese qui sotto.")

    st.divider()
    st.markdown("**➕ Aggiungi spese**")
    modo = st.segmented_control(
        "Da dove", ["📅 Nel periodo del viaggio", "🕐 Prima o dopo il viaggio", "✍️ A mano", "📄 Da un file Excel"],
        default="📅 Nel periodo del viaggio", key=f"vg_modo_{vid}", label_visibility="collapsed")
    if modo == "📅 Nel periodo del viaggio":
        _proposta(v, df, v["inizio_d"] - timedelta(days=1), v["fine_d"] + timedelta(days=1), nel_periodo=True)
    elif modo == "🕐 Prima o dopo il viaggio":
        st.caption("Voli, hotel, parcheggi e biglietti pagati in anticipo (o spese arrivate dopo il rientro).")
        c1, c2, c3 = st.columns([1, 1, 2])
        dal = c1.date_input("Dal", v["inizio_d"] - timedelta(days=180), format="DD/MM/YYYY", key=f"vg_fp_dal_{vid}")
        al = c2.date_input("Al", v["fine_d"] + timedelta(days=45), format="DD/MM/YYYY", key=f"vg_fp_al_{vid}")
        testo = c3.text_input("Cerca nella descrizione", key=f"vg_fp_txt_{vid}",
                              placeholder="es. easyjet, booking, hotel…")
        _proposta(v, df, dal, al, nel_periodo=False, testo=testo)
    elif modo == "✍️ A mano":
        _a_mano(v)
    elif modo == "📄 Da un file Excel":
        _da_excel(v)


def _estera(r) -> bool:
    return (isinstance(r.get("valuta"), str) and r["valuta"].strip().upper() not in ("", "EUR")
            and pd.notna(r.get("importo_valuta")))


def _simile(r, manuali: pd.DataFrame) -> bool:
    """La spesa c'è già nel report come riga inserita a mano (stesso importo, data vicina)?"""
    if manuali.empty:
        return False
    vicine = manuali[(abs(manuali["importo"] - r["importo"]) < 0.015)
                     & (manuali["data"].apply(lambda d: abs((d - r["data"]).days) <= 3))]
    return not vicine.empty


def _proposta(v: dict, report: pd.DataFrame, dal: date, al: date, nel_periodo: bool, testo: str = ""):
    vid = v["id"]
    mov = movimenti_spesa(dal, al)
    if mov.empty:
        st.caption("Nessuna spesa in questo periodo nella sezione Spese e Gestione Patrimoniale.")
        return
    altri = mov[mov["viaggio_id"].notna() & (mov["viaggio_id"] != vid)]
    mov = mov[mov["viaggio_id"].isna()]
    if nel_periodo:
        mov = mov[~((mov["data"] < v["inizio_d"]) | (mov["data"] > v["fine_d"]))
                  | mov["categoria"].isin(["Viaggi e vacanze"])]
    if testo.strip():
        mov = mov[mov["descrizione"].str.contains(re.escape(testo.strip()), case=False, na=False)]
    if mov.empty:
        st.success("Tutte le spese di questo periodo sono già nel report (o non ce ne sono altre).")
        return
    manuali = report[report["movimento_id"].isna()] if not report.empty else pd.DataFrame()
    mov = mov.copy()
    mov["gia"] = mov.apply(lambda r: _simile(r, manuali), axis=1)
    if nel_periodo:
        mov["Aggiungi"] = ~mov["categoria"].isin(CAT_SPESE_ESCLUSE) & ~mov["gia"]
    else:
        mov["Aggiungi"] = mov["categoria"].isin(["Viaggi e vacanze"]) & ~mov["gia"] & bool(testo.strip())
    mov["Nota"] = mov["gia"].map({True: "già nel report (inserita a mano)?", False: ""})
    mov["netto"] = mov["importo"] - mov["rimborsato"]
    vista = pd.DataFrame({"Aggiungi": mov["Aggiungi"], "Data": mov["data"], "Descrizione": mov["descrizione"],
                          "Categoria spese": mov["categoria"].fillna(""), "€": mov["importo"],
                          "Rimborsato": mov["rimborsato"].where(mov["rimborsato"] > 0),
                          "In valuta": mov.apply(lambda r: f"{r['importo_valuta']:,.2f} {r['valuta']}"
                                                 if _estera(r) else "", axis=1),
                          "Pagamento": mov.apply(_metodo, axis=1), "Nota": mov["Nota"]})
    st.caption(f"{len(vista)} spese dal {_it(dal)} al {_it(al)}"
               + (" (compreso il giorno prima e dopo, e le spese «Viaggi e vacanze»)" if nel_periodo else "")
               + ". Spunta quelle del viaggio."
               + (f" {len(altri)} spese sono già in altri viaggi e non sono mostrate." if len(altri) else ""))
    chiave = f"vg_prop_{vid}_{nel_periodo}_{st.session_state.get(f'vg_spv_{vid}', 0)}"
    ed = st.data_editor(vista, hide_index=True, width="stretch", key=chiave,
                        disabled=[c for c in vista.columns if c != "Aggiungi"],
                        column_config={"Data": st.column_config.DateColumn(format="DD/MM/YYYY"),
                                       "€": st.column_config.NumberColumn(format="%.2f"),
                                       "Rimborsato": st.column_config.NumberColumn(
                                           format="%.2f", help="Parte che altri ti hanno restituito: "
                                                               "nel report va la tua quota."),
                                       "Descrizione": st.column_config.TextColumn(width="large")})
    scelti = mov[ed["Aggiungi"].values]
    if st.button(f"➕ Aggiungi {len(scelti)} spese al report", type="primary", disabled=scelti.empty,
                 key=chiave + "_ok"):
        righe = [dict(movimento_id=int(r["id"]), data=r["data"], descrizione=r["descrizione"],
                      categoria=categoria_di(r["descrizione"], r["categoria"]), importo=r["netto"],
                      valuta=r["valuta"] if _estera(r) else None,
                      importo_valuta=float(r["importo_valuta"]) if _estera(r) else None, metodo=_metodo(r),
                      note=f"Rimborsati {_euro(r['rimborsato'])} (spesa totale {_euro(r['importo'])})"
                      if r["rimborsato"] > 0 else None) for _, r in scelti.iterrows()]
        aggiungi_spese(vid, righe)
        st.session_state[f"vg_spv_{vid}"] = st.session_state.get(f"vg_spv_{vid}", 0) + 1
        st.session_state["vg_flash"] = f"Aggiunte {len(righe)} spese al report."
        st.rerun()


def _a_mano(v: dict):
    vid = v["id"]
    st.caption("Per contanti spesi sul posto, spese pagate da altri che ti hanno chiesto la quota, ecc. "
               "Queste righe restano solo nel report del viaggio.")
    k = f"vg_man_{vid}_{st.session_state.get(f'vg_manv_{vid}', 0)}"
    c1, c2, c3 = st.columns([1.2, 3, 1.5])
    data = c1.date_input("Data", min(max(date.today(), v["inizio_d"]), v["fine_d"]), format="DD/MM/YYYY",
                         key=k + "_d")
    desc = c2.text_input("Descrizione", key=k + "_desc", placeholder="es. Taverna sul porto")
    cat = c3.selectbox("Categoria", CATEGORIE, index=CATEGORIE.index(categoria_di(desc)), key=k + "_cat")
    valute = list(dict.fromkeys(["EUR", *([v["valuta"]] if v.get("valuta") else []), *VALUTE]))
    c1, c2, c3, c4 = st.columns([1, 1.4, 1.8, 2.3])
    val = c1.selectbox("Valuta", valute, index=valute.index(v["valuta"]) if v.get("valuta") in valute else 0,
                       key=k + "_val", help="Per una spesa in un'altra valuta l'importo in euro è calcolato al "
                                            "cambio BCE del giorno, lo stesso usato nella sezione Spese.")
    imp_v = c2.number_input(f"Importo {val}", min_value=0.0, step=1.0, format="%.2f", key=k + "_impv")
    imp, cambio = in_euro(imp_v, val, data)
    if val != "EUR":
        c3.markdown(f"<div style='padding-top:1.9rem'>= <b>{_euro(imp)}</b></div>" if cambio else
                    "<div style='padding-top:1.9rem'>⚠️ cambio non disponibile</div>", unsafe_allow_html=True)
        if cambio:
            c3.caption(f"1 € = {cambio:,.4f} {val} (BCE)".replace(",", "X").replace(".", ",").replace("X", "."))
    metodo = c4.text_input("Pagamento", "Contanti", key=k + "_met")
    if st.button("➕ Aggiungi", type="primary", key=k + "_ok", disabled=not (desc.strip() and imp and imp > 0)):
        aggiungi_spese(vid, [dict(data=data, descrizione=desc.strip(), categoria=cat, importo=imp,
                                  valuta=val if val != "EUR" else None, importo_valuta=imp_v if val != "EUR" else None,
                                  metodo=metodo.strip())])
        st.session_state[f"vg_manv_{vid}"] = st.session_state.get(f"vg_manv_{vid}", 0) + 1
        st.session_state[f"vg_spv_{vid}"] = st.session_state.get(f"vg_spv_{vid}", 0) + 1
        st.session_state["vg_flash"] = "Spesa aggiunta."
        st.rerun()


def _da_excel(v: dict):
    vid = v["id"]
    st.caption("Per i viaggi di cui hai già un file di spese (come Spese_Istanbul o Spese_Sifnos): le righe "
               "entrano nel report come inserite a mano. Dopo, le stesse spese non ti verranno riproposte dalla "
               "sezione Spese (vengono segnalate come «già nel report»).")
    k = f"vg_xls_{vid}_{st.session_state.get(f'vg_spv_{vid}', 0)}"
    f = st.file_uploader("File spese (.xlsx)", type=["xlsx"], key=k)
    if not f:
        return
    try:
        righe = xl.leggi_spese(f.getvalue())
    except Exception as e:
        st.error(f"Non riesco a leggere il file: {e}")
        return
    if not righe:
        st.warning("Nel file non ho trovato righe con data e importo.")
        return
    prev = pd.DataFrame(righe)
    st.markdown(f"**{len(prev)} spese** per {_euro(prev['importo'].sum())}")
    st.dataframe(prev.rename(columns={"data": "Data", "descrizione": "Descrizione", "importo": "€",
                                      "valuta": "Valuta", "importo_valuta": "In valuta", "metodo": "Pagamento",
                                      "note": "Note"}), hide_index=True, width="stretch",
                 column_config={"Data": st.column_config.DateColumn(format="DD/MM/YYYY")})
    if st.button(f"📥 Aggiungi {len(prev)} spese al report", type="primary", key=k + "_ok"):
        for r in righe:
            r["categoria"] = categoria_di(r["descrizione"])
        aggiungi_spese(vid, righe)
        st.session_state[f"vg_spv_{vid}"] = st.session_state.get(f"vg_spv_{vid}", 0) + 1
        st.session_state["vg_flash"] = f"Importate {len(righe)} spese dal file."
        st.rerun()


# ---- Hotel ---------------------------------------------------------------
def _tab_hotel(v: dict):
    vid = v["id"]
    ver = st.session_state.get(f"vg_hov_{vid}", 0)
    df = db.leggi_df("SELECT id, nome, luogo, check_in, check_out, prezzo, conferma, indirizzo, note "
                     "FROM vg_hotel WHERE viaggio_id = ? ORDER BY check_in, id", (vid,))
    for c in ("check_in", "check_out"):
        df[c] = pd.to_datetime(df[c], errors="coerce").dt.date
    st.caption("Una riga per ogni struttura. Aggiungi righe con il **+** in fondo alla tabella.")
    ed = st.data_editor(
        df, hide_index=True, num_rows="dynamic", width="stretch", key=f"vg_hoed_{vid}_{ver}",
        column_order=["nome", "luogo", "check_in", "check_out", "prezzo", "conferma", "indirizzo", "note"],
        column_config={"nome": st.column_config.TextColumn("Hotel", width="medium", required=True),
                       "luogo": st.column_config.TextColumn("Località"),
                       "check_in": st.column_config.DateColumn("Check-in", format="DD/MM/YYYY",
                                                               default=v["inizio_d"]),
                       "check_out": st.column_config.DateColumn("Check-out", format="DD/MM/YYYY",
                                                                default=v["fine_d"]),
                       "prezzo": st.column_config.NumberColumn("Prezzo €", format="%.2f"),
                       "conferma": st.column_config.TextColumn("N° prenotazione"),
                       "indirizzo": st.column_config.TextColumn("Indirizzo o link", width="medium"),
                       "note": st.column_config.TextColumn("Note (cancellazione, colazione…)", width="medium")})
    if st.button("💾 Salva hotel", key=f"vg_hosalva_{vid}_{ver}", type="primary"):
        with db.connessione() as conn:
            conn.execute("DELETE FROM vg_hotel WHERE viaggio_id = ?", (vid,))
            for _, r in ed.iterrows():
                if not str(r.get("nome") or "").strip():
                    continue
                conn.execute("""INSERT INTO vg_hotel (viaggio_id, nome, luogo, check_in, check_out, prezzo, conferma,
                                indirizzo, note) VALUES (?,?,?,?,?,?,?,?,?)""",
                             (vid, r["nome"].strip(), _testo(r.get("luogo")) or None, _iso(r.get("check_in")),
                              _iso(r.get("check_out")), None if pd.isna(r.get("prezzo")) else float(r["prezzo"]),
                              _testo(r.get("conferma")) or None, _testo(r.get("indirizzo")) or None,
                              _testo(r.get("note")) or None))
        st.session_state[f"vg_hov_{vid}"] = ver + 1
        st.session_state["vg_flash"] = "Hotel salvati."
        st.rerun()
    if not df.empty:
        notti = sum(((r["check_out"] - r["check_in"]).days for _, r in df.iterrows()
                     if isinstance(r["check_in"], date) and isinstance(r["check_out"], date)), 0)
        buchi = _notti_scoperte(v, df)
        st.caption(f"Notti prenotate: **{notti}** su {(v['fine_d'] - v['inizio_d']).days}"
                   + (f" · ⚠️ notti senza hotel: {', '.join(_it(d) for d in buchi)}" if buchi else ""))


def _iso(x):
    return x.isoformat() if isinstance(x, date) else None


def _notti_scoperte(v: dict, hotel: pd.DataFrame) -> list[date]:
    coperte = set()
    for _, r in hotel.iterrows():
        if isinstance(r["check_in"], date) and isinstance(r["check_out"], date):
            d = r["check_in"]
            while d < r["check_out"]:
                coperte.add(d)
                d += timedelta(days=1)
    tutte = [v["inizio_d"] + timedelta(days=i) for i in range((v["fine_d"] - v["inizio_d"]).days)]
    return [d for d in tutte if d not in coperte]


# ---- Documenti -------------------------------------------------------------
def _tab_documenti(v: dict):
    vid = v["id"]
    st.caption("Biglietti, prenotazioni, voucher, carte d'imbarco… Sono solo per questo viaggio: quando non "
               "servono più puoi svuotare l'archivio.")
    ver = st.session_state.get(f"vg_dov_{vid}", 0)
    c1, c2 = st.columns([3, 1.3])
    files = c1.file_uploader("Aggiungi documenti", accept_multiple_files=True, key=f"vg_doup_{vid}_{ver}")
    tipo = c2.selectbox("Tipo", TIPI_DOC, key=f"vg_dotipo_{vid}")
    if files and st.button(f"📎 Salva {len(files)} document{'o' if len(files) == 1 else 'i'}", type="primary",
                           key=f"vg_dook_{vid}_{ver}"):
        cartella = CARTELLA / str(vid)
        cartella.mkdir(parents=True, exist_ok=True)
        with db.connessione() as conn:
            for f in files:
                base = re.sub(r"[^\w.\- ]", "_", f.name).strip() or "documento"
                dest, n = cartella / base, 1
                while dest.exists():
                    stem, _, ext = base.rpartition(".")
                    dest = cartella / (f"{stem}_{n}.{ext}" if stem else f"{base}_{n}")
                    n += 1
                dest.write_bytes(f.getvalue())
                conn.execute("INSERT INTO vg_documenti (viaggio_id, nome, tipo, percorso) VALUES (?,?,?,?)",
                             (vid, f.name, tipo, db.percorso_relativo(dest)))
        st.session_state[f"vg_dov_{vid}"] = ver + 1
        st.rerun()

    docs = db.leggi("SELECT * FROM vg_documenti WHERE viaggio_id = ? ORDER BY tipo, id", (vid,))
    if not docs:
        return
    if v["fine_d"] < date.today() - timedelta(days=60):
        st.info("Il viaggio è finito da più di due mesi: se questi documenti non ti servono più, "
                "puoi svuotare l'archivio (in fondo).")
    for d in docs:
        f = db.percorso_assoluto(d["percorso"])
        c1, c2, c3 = st.columns([4, 1.5, .6], vertical_alignment="center")
        if f.exists():
            c1.download_button(f"📄 {d['nome']}", f.read_bytes(), file_name=d["nome"], key=f"vg_dodl_{d['id']}")
        else:
            c1.caption(f"📄 {d['nome']} (file non trovato)")
        c2.caption(d["tipo"] or "")
        if c3.button("🗑️", key=f"vg_dodel_{d['id']}", help="Elimina questo documento"):
            _cancella_file(d["percorso"])
            db.esegui("DELETE FROM vg_documenti WHERE id = ?", (d["id"],))
            st.rerun()
    with st.popover("🧹 Svuota l'archivio di questo viaggio"):
        st.write(f"Verranno eliminati tutti i {len(docs)} documenti caricati per questo viaggio.")
        if st.button("Elimina tutti i documenti", type="primary", key=f"vg_dosvuota_{vid}"):
            for d in docs:
                _cancella_file(d["percorso"])
            db.esegui("DELETE FROM vg_documenti WHERE viaggio_id = ?", (vid,))
            st.rerun()


# ---- Coperture -------------------------------------------------------------
def _tab_coperture(v: dict):
    _vantaggi_carte(v)
    if not (_tab_esiste("ass_coperture") and _tab_esiste("ass_polizze")):
        st.info("Carica le tue polizze nella sezione **Assicurazioni, Scadenze e Carte**: qui vedrai quelle "
                "che ti coprono in viaggio.")
        return
    cop = db.leggi_df("""SELECT c.area, c.garanzia, c.massimale, c.franchigia, c.note, p.compagnia, p.prodotto, p.tipo
                         FROM ass_coperture c JOIN ass_polizze p ON p.id = c.polizza_id
                         WHERE p.stato != 'Chiusa' AND (c.area LIKE 'Viaggio%' OR c.area IN
                               ('Noleggio auto', 'Assistenza', 'Furto e uso fraudolento carte'))
                         ORDER BY c.area, p.compagnia""").fillna("")
    if cop.empty:
        st.info("Nessuna copertura di viaggio tra le polizze caricate.")
        return
    carte = cop[cop["tipo"] == "Carta di credito"]
    if not carte.empty:
        nomi = ", ".join(sorted({f"{r['compagnia']} {r['prodotto']}".strip() for _, r in carte.iterrows()}))
        st.warning(f"💳 Le coperture delle carte di solito valgono **solo se il viaggio è pagato con la carta** "
                   f"({nomi}): controlla le condizioni prima di prenotare.")
    for area, g in cop.groupby("area", sort=False):
        st.markdown(f"**{area}**")
        for _, r in g.iterrows():
            icona = {"Personale": "👤", "Aziendale": "🏢", "Carta di credito": "💳"}.get(r["tipo"], "")
            st.markdown(f"{icona} {r['compagnia']} {('· ' + r['prodotto']) if r['prodotto'] else ''} — "
                        f"{r['garanzia']}" + (f" · **{r['massimale']}**" if r["massimale"] else "")
                        + (f" · franchigia {r['franchigia']}" if r["franchigia"] else "")
                        + (f"  \n<span style='color:#666;font-size:.85em'>{html.escape(r['note'])}</span>"
                           if r["note"] else ""), unsafe_allow_html=True)


def _vantaggi_carte(v: dict):
    """Vantaggi di viaggio delle carte (lounge, fast track, hotel, noleggio, crediti) dalla sezione Carte."""
    if not _tab_esiste("ass_vantaggi"):
        return
    from . import _ass_carte as carte
    df = carte.vantaggi(tipi=carte.VIAGGIO)
    if df.empty:
        st.caption("💳 Nessun vantaggio di viaggio registrato per le tue carte (sezione Assicurazioni → 💳 Carte).")
        return
    st.markdown("#### 💳 Vantaggi delle carte")
    residui = {c["id"]: c for c in carte.crediti(min(max(date.today(), v["inizio_d"]), v["fine_d"]))}
    for tipo in [t for t in carte.TIPI if t in carte.VIAGGIO]:
        g = df[df["tipo"] == tipo]
        if g.empty:
            continue
        st.markdown(f"**{carte.ICONE[tipo]} {tipo}**")
        for _, r in g.iterrows():
            scad = _d(r["valido_fino"])
            scaduto = scad and scad < v["inizio_d"]
            extra = ""
            if r["id"] in residui:
                c = residui[r["id"]]
                extra = f" · restano **{_euro(c['resta'])}** entro il {_it(c['al'])}"
            st.markdown(("~~" if scaduto else "") + f"{html.escape(r['titolo'])}" + ("~~" if scaduto else "")
                        + f" — {r['carta']}" + (" (carta in arrivo)" if r["stato_carta"] == "Richiesta" else "")
                        + (f" · {html.escape(r['valore'])}" if isinstance(r["valore"], str) and r["valore"] else "")
                        + extra + (" · ⚠️ scaduto prima del viaggio" if scaduto else "")
                        + (f"  \n<span style='color:#666;font-size:.85em'>{html.escape(r['condizioni'])}</span>"
                           if isinstance(r["condizioni"], str) and r["condizioni"] else ""), unsafe_allow_html=True)
    st.divider()


# --------------------------------------------------------------------------
# Interfaccia: confronto tra anni
# --------------------------------------------------------------------------
def _giorni_per_anno(r: dict) -> dict[int, int]:
    out: dict[int, int] = {}
    for a in range(r["inizio_d"].year, r["fine_d"].year + 1):
        ini, fin = max(r["inizio_d"], date(a, 1, 1)), min(r["fine_d"], date(a, 12, 31))
        out[a] = (fin - ini).days + 1
    return out


def _spese_sezione_viaggi() -> dict[int, float]:
    """Totale annuo della categoria «Viaggi e vacanze» nella sezione Spese (per confronto)."""
    if not _tab_esiste("pat_movimenti"):
        return {}
    righe = db.leggi("""SELECT substr(m.data, 1, 4) AS anno, SUM(m.importo) AS tot FROM pat_movimenti m
                        JOIN pat_categorie c ON c.id = m.categoria_id
                        WHERE c.nome = 'Viaggi e vacanze' GROUP BY 1""")
    return {int(r["anno"]): float(r["tot"] or 0) for r in righe}


def sezione_confronto():
    tutti = [r for r in viaggi() if r["tipo"] == "Viaggio"]
    if not tutti:
        st.info("Nessun viaggio ancora: importa il planner o aggiungi i viaggi dal **🗓️ Planner**.")
        return
    spese = db.leggi_df("SELECT viaggio_id, categoria, importo FROM vg_spese")
    per_viaggio = spese.groupby("viaggio_id")["importo"].sum().to_dict() if not spese.empty else {}
    anni_tutti = sorted({a for r in tutti for a in _giorni_per_anno(r)})
    anni = st.multiselect("Anni da confrontare", anni_tutti, default=anni_tutti[-4:], key="vg_conf_anni")
    if not anni:
        return
    sezione = _spese_sezione_viaggi()

    righe, viaggi_tab = [], []
    for a in sorted(anni):
        dell_anno = [r for r in tutti if r["inizio_d"].year == a]
        con_report = [r for r in dell_anno if r["id"] in per_viaggio]
        giorni = sum(_giorni_per_anno(r).get(a, 0) for r in tutti)
        tot = sum(per_viaggio.get(r["id"], 0) for r in dell_anno)
        giorni_report = sum((r["fine_d"] - r["inizio_d"]).days + 1 for r in con_report)
        righe.append({"Anno": str(a), "Viaggi": len(dell_anno), "Giorni in viaggio": giorni,
                      "Con report spese": f"{len(con_report)} su {len(dell_anno)}",
                      "Spese nei report": tot or NAN,
                      "Media per viaggio": tot / len(con_report) if con_report else NAN,
                      "Media al giorno": tot / giorni_report if giorni_report else NAN,
                      "«Viaggi e vacanze» nella sezione Spese": sezione.get(a, NAN)})
        for r in dell_anno:
            gg = (r["fine_d"] - r["inizio_d"]).days + 1
            t = per_viaggio.get(r["id"])
            viaggi_tab.append({"Viaggio": r["nome"], "Anno": str(a), "Genere": r.get("genere") or "—",
                               "Dal": r["inizio_d"], "Giorni": gg, "Spese": t if t else NAN,
                               "Al giorno": t / gg if t else NAN,
                               "A persona": t / (r["persone"] or 1) if t else NAN, "id": r["id"]})
    tab = pd.DataFrame(righe)
    st.dataframe(tab, hide_index=True, width="stretch",
                 column_config={c: st.column_config.NumberColumn(format="€ %.0f") for c in
                                ("Spese nei report", "Media per viaggio", "Media al giorno",
                                 "«Viaggi e vacanze» nella sezione Spese")})
    st.caption("Le spese contano solo i viaggi con il report compilato. L'ultima colonna è il totale della "
               "categoria «Viaggi e vacanze» nella sezione Spese, utile come riferimento per gli anni senza report.")

    vt = pd.DataFrame(viaggi_tab)
    c1, c2 = st.columns(2)
    with c1:
        st.markdown("**Giorni in viaggio per genere**")
        gg = pd.DataFrame([{"Anno": str(a), "Genere": r.get("genere") or "Da classificare", "Giorni": n}
                           for r in tutti for a, n in _giorni_per_anno(r).items() if a in anni])
        st.altair_chart(alt.Chart(gg).mark_bar().encode(
            x=alt.X("Anno:N", title=None), y=alt.Y("sum(Giorni):Q", title="Giorni"),
            color=alt.Color("Genere:N", legend=alt.Legend(orient="bottom", columns=3, title=None)),
            tooltip=["Anno", "Genere", alt.Tooltip("sum(Giorni):Q", title="Giorni")]).properties(height=300),
            width="stretch")
    with c2:
        st.markdown("**Spese per categoria**")
        if spese.empty:
            st.caption("Nessun report spese ancora.")
        else:
            anno_di = {r["id"]: str(r["inizio_d"].year) for r in tutti}
            sp = spese.assign(Anno=spese["viaggio_id"].map(anno_di)).dropna(subset=["Anno"])
            sp = sp[sp["Anno"].isin([str(a) for a in anni])]
            sp["categoria"] = sp["categoria"].fillna("📦 Altro")
            st.altair_chart(alt.Chart(sp).mark_bar().encode(
                x=alt.X("Anno:N", title=None), y=alt.Y("sum(importo):Q", title="€", axis=alt.Axis(format=",.0f")),
                color=alt.Color("categoria:N", legend=alt.Legend(orient="bottom", columns=2, title=None)),
                tooltip=["Anno", alt.Tooltip("categoria:N", title="Categoria"),
                         alt.Tooltip("sum(importo):Q", title="€", format=",.0f")]).properties(height=300),
                width="stretch")

    con_spese = vt[vt["Spese"].notna()] if not vt.empty else vt
    if not con_spese.empty:
        st.markdown("**Costo medio al giorno per genere**")
        g = con_spese.assign(tot=con_spese["Spese"]).groupby("Genere").agg(tot=("tot", "sum"),
                                                                             giorni=("Giorni", "sum"))
        g = (g["tot"] / g["giorni"]).rename("al giorno").reset_index()
        st.altair_chart(alt.Chart(g).mark_bar(color="#7B1E3A", cornerRadiusEnd=3).encode(
            x=alt.X("al giorno:Q", title="€ al giorno", axis=alt.Axis(format=",.0f")),
            y=alt.Y("Genere:N", sort="-x", title=None),
            tooltip=["Genere", alt.Tooltip("al giorno:Q", format=",.0f", title="€ al giorno")]).properties(
            height=34 * len(g) + 10), width="stretch")
        st.markdown("**Classifica dei viaggi per spesa**")
        st.dataframe(con_spese.sort_values("Spese", ascending=False).drop(columns="id"), hide_index=True,
                     width="stretch",
                     column_config={"Dal": st.column_config.DateColumn(format="DD/MM/YYYY"),
                                    **{c: st.column_config.NumberColumn(format="€ %.0f")
                                       for c in ("Spese", "Al giorno", "A persona")}})

    with st.expander(f"🏷️ Classifica i viaggi per genere ({int((vt['Genere'] == '—').sum())} da fare)"
                     if not vt.empty else "🏷️ Classifica i viaggi per genere"):
        if vt.empty:
            return
        ed = st.data_editor(vt[["id", "Viaggio", "Anno", "Dal", "Genere"]].replace({"Genere": {"—": None}}),
                            hide_index=True, width="stretch", disabled=["id", "Viaggio", "Anno", "Dal"],
                            column_order=["Viaggio", "Anno", "Dal", "Genere"],
                            key=f"vg_conf_gen_{st.session_state.get('vg_genv', 0)}",
                            column_config={"Dal": st.column_config.DateColumn(format="DD/MM/YYYY"),
                                           "Genere": st.column_config.SelectboxColumn(options=GENERI)})
        if st.button("💾 Salva i generi", type="primary", key="vg_conf_gen_ok"):
            for _, r in ed.iterrows():
                db.esegui("UPDATE vg_viaggi SET genere = ? WHERE id = ?",
                          (r["Genere"] if isinstance(r["Genere"], str) else None, int(r["id"])))
            st.session_state["vg_genv"] = st.session_state.get("vg_genv", 0) + 1
            st.session_state["vg_flash"] = "Generi salvati."
            st.rerun()


# --------------------------------------------------------------------------
SEZIONI = ["🗓️ Planner", "🧳 Scheda viaggio", "📊 Confronto anni"]


def render():
    with db.connessione() as conn:
        init_db(conn)
    st.title(f"{MODULE_INFO['icona']} {MODULE_INFO['titolo']}")
    if msg := st.session_state.pop("vg_flash", None):
        st.toast(msg, icon="✅")
    if (vai := st.session_state.pop("vg_vai", None)) is not None:
        st.session_state["vg_sezione"] = "🧳 Scheda viaggio"
        st.session_state["vg_sel"] = vai
    if st.session_state.get("vg_sezione") not in (None, *SEZIONI):
        st.session_state.pop("vg_sezione")
    sezione = st.radio("Sezione", SEZIONI, horizontal=True, key="vg_sezione", label_visibility="collapsed")
    st.divider()
    {"🗓️ Planner": sezione_planner, "🧳 Scheda viaggio": sezione_scheda,
     "📊 Confronto anni": sezione_confronto}[sezione]()
