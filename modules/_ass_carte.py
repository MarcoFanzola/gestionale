"""
Assicurazioni, Scadenze e Carte - parte Carte
=============================================
Per ogni carta (Fineco Gold World, Amex Platinum, …): canone, stato e soprattutto i **vantaggi**
(lounge, fast track, hotel, noleggio, crediti annuali, sconti e cashback…), letti dai documenti con l'AI.
I crediti con un importo annuo si possono "spendere": l'app tiene il conto di quanto resta e avvisa prima
che scadano. Le coperture assicurative delle carte restano tra le polizze (tipo «Carta di credito»).
"""
from __future__ import annotations

import html
import json
import re
from datetime import date

import pandas as pd
import streamlit as st

import database as db

from . import _ass_ai as lettore

SCHEMA = """
CREATE TABLE IF NOT EXISTS ass_carte (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    nome        TEXT NOT NULL,
    emittente   TEXT,
    circuito    TEXT,
    canone      REAL,
    rinnovo     TEXT,               -- data di addebito del canone (ricorrenza annua)
    addebito_su TEXT,               -- conto su cui arrivano gli addebiti
    stato       TEXT DEFAULT 'Attiva',
    note        TEXT,
    creata      TEXT DEFAULT (datetime('now','localtime'))
);
CREATE TABLE IF NOT EXISTS ass_vantaggi (
    id            INTEGER PRIMARY KEY AUTOINCREMENT,
    carta_id      INTEGER NOT NULL REFERENCES ass_carte(id) ON DELETE CASCADE,
    tipo          TEXT,
    titolo        TEXT,
    valore        TEXT,
    importo_annuo REAL,             -- per i crediti da spendere (es. 200 € l'anno)
    frequenza     TEXT,
    condizioni    TEXT,
    come_usarlo   TEXT,
    valido_fino   TEXT
);
CREATE TABLE IF NOT EXISTS ass_vantaggi_uso (
    id           INTEGER PRIMARY KEY AUTOINCREMENT,
    vantaggio_id INTEGER NOT NULL REFERENCES ass_vantaggi(id) ON DELETE CASCADE,
    data         TEXT NOT NULL,
    importo      REAL,
    nota         TEXT
);
CREATE TABLE IF NOT EXISTS ass_carte_documenti (
    id       INTEGER PRIMARY KEY AUTOINCREMENT,
    carta_id INTEGER NOT NULL REFERENCES ass_carte(id) ON DELETE CASCADE,
    nome     TEXT,
    percorso TEXT,
    caricato TEXT DEFAULT (datetime('now','localtime'))
);
"""

TIPI = ["Lounge aeroporti", "Fast track", "Hotel e status", "Noleggio auto", "Crediti e rimborsi",
        "Sconti e cashback", "Programma punti", "Assistenza e concierge", "Altro"]
ICONE = {"Lounge aeroporti": "🛋️", "Fast track": "⚡", "Hotel e status": "🏨", "Noleggio auto": "🚗",
         "Crediti e rimborsi": "🎁", "Sconti e cashback": "💸", "Programma punti": "⭐",
         "Assistenza e concierge": "🛎️", "Altro": "•"}
VIAGGIO = {"Lounge aeroporti", "Fast track", "Hotel e status", "Noleggio auto", "Crediti e rimborsi"}
FREQUENZE = ["Annuale", "Semestrale", "Trimestrale", "Mensile", "Per viaggio", "Illimitato", "Una tantum"]
STATI = ["Attiva", "Richiesta", "Chiusa"]
CIRCUITI = ["American Express", "Mastercard", "Visa", "Altro"]
CARTELLA = db.ARCHIVIO_DIR / "carte"

ISTRUZIONI = f"""Sei un esperto di carte di credito e dei loro programmi vantaggi. Ricevi uno o più documenti
(brochure, termini e condizioni, pagine dei vantaggi) che riguardano la STESSA carta o lo stesso programma
(es. Mastercard Reserved, Amex Platinum). Rispondi SOLO con un oggetto JSON valido:
{{
  "nome": "nome della carta (es. Carta Platino American Express, Fineco Gold World)",
  "emittente": "banca o società che la emette",
  "circuito": "American Express" | "Mastercard" | "Visa" | "Altro",
  "canone": canone annuo in euro (numero) o null,
  "vantaggi": [
    {{"tipo": una tra {json.dumps(TIPI, ensure_ascii=False)},
      "titolo": "nome breve del vantaggio (es. Accesso lounge Priority Pass)",
      "valore": "in breve quanto vale o cosa dà (es. ingressi illimitati + 1 ospite, 200 € l'anno)",
      "importo_annuo": se è un credito/rimborso in euro da usare entro un periodo, l'importo annuo totale
                       (numero), altrimenti null,
      "frequenza": una tra {json.dumps(FREQUENZE, ensure_ascii=False)} o null,
      "condizioni": "condizioni essenziali in una o due frasi (es. solo prenotando tramite il portale; elenco
                     aeroporti; va attivato nell'app)",
      "come_usarlo": "cosa fare per usarlo (es. mostra la carta al varco, registrati su …)" o null,
      "valido_fino": "AAAA-MM-GG" se il documento indica una scadenza del vantaggio, altrimenti null}}
  ]
}}
Regole:
- Elenca tutti i vantaggi NON assicurativi (le coperture assicurative vengono gestite a parte: ignorale).
- Per il fast track e le lounge riporta nelle condizioni gli aeroporti indicati e le eventuali date di validità.
- Non inventare nulla che non sia nei documenti. Importi come numeri con il punto decimale.
"""


def init_db(conn):
    conn.executescript(SCHEMA)


def _d(x) -> date | None:
    try:
        return date.fromisoformat(str(x)[:10]) if x else None
    except ValueError:
        return None


def _it(d) -> str:
    d = d if isinstance(d, date) else _d(d)
    return d.strftime("%d/%m/%Y") if d else "—"


def _euro(x) -> str:
    if x is None or (isinstance(x, float) and pd.isna(x)):
        return "—"
    return f"{x:,.2f} €".replace(",", "X").replace(".", ",").replace("X", ".")


def _testo(x) -> str:
    return x.strip() if isinstance(x, str) else ""


# --------------------------------------------------------------------------
# Dati
# --------------------------------------------------------------------------
def carte(stati: tuple[str, ...] = ("Attiva", "Richiesta")) -> list[dict]:
    segnaposti = ",".join("?" * len(stati))
    return db.leggi(f"SELECT * FROM ass_carte WHERE stato IN ({segnaposti}) ORDER BY stato, nome", stati)


def vantaggi(carta_id: int | None = None, tipi: set[str] | None = None) -> pd.DataFrame:
    df = db.leggi_df("""SELECT v.*, c.nome AS carta, c.stato AS stato_carta FROM ass_vantaggi v
                        JOIN ass_carte c ON c.id = v.carta_id
                        WHERE c.stato != 'Chiusa' AND (? IS NULL OR v.carta_id = ?)
                        ORDER BY c.nome, v.id""", (carta_id, carta_id))
    if tipi is not None and not df.empty:
        df = df[df["tipo"].isin(tipi)]
    return df


def periodo_corrente(frequenza: str | None, oggi: date | None = None) -> tuple[date, date]:
    """Inizio e fine del periodo in cui va usato un credito (anno solare, semestre, trimestre, mese)."""
    oggi = oggi or date.today()
    if frequenza == "Semestrale":
        m = 1 if oggi.month <= 6 else 7
        return date(oggi.year, m, 1), date(oggi.year, m + 5, 30 if m == 1 else 31)
    if frequenza == "Trimestrale":
        m = 3 * ((oggi.month - 1) // 3) + 1
        fine = date(oggi.year, m + 2, [31, 30, 30, 31][(m - 1) // 3])
        return date(oggi.year, m, 1), fine
    if frequenza == "Mensile":
        import calendar
        return date(oggi.year, oggi.month, 1), date(oggi.year, oggi.month,
                                                    calendar.monthrange(oggi.year, oggi.month)[1])
    return date(oggi.year, 1, 1), date(oggi.year, 12, 31)


def importo_periodo(v: dict) -> float | None:
    """Quota del credito annuo disponibile nel periodo corrente."""
    if not v.get("importo_annuo"):
        return None
    div = {"Semestrale": 2, "Trimestrale": 4, "Mensile": 12}.get(v.get("frequenza"), 1)
    return float(v["importo_annuo"]) / div


def crediti(oggi: date | None = None) -> list[dict]:
    """Crediti da spendere nel periodo corrente, con quanto usato e quanto resta."""
    oggi = oggi or date.today()
    df = vantaggi()
    if df.empty:
        return []
    out = []
    for _, v in df[df["importo_annuo"].notna()].iterrows():
        v = v.to_dict()
        dal, al = periodo_corrente(v.get("frequenza"), oggi)
        usato = db.leggi_valore("SELECT COALESCE(SUM(importo), 0) FROM ass_vantaggi_uso WHERE vantaggio_id = ? "
                                "AND data BETWEEN ? AND ?", (v["id"], dal.isoformat(), al.isoformat()), 0) or 0
        disp = importo_periodo(v) or 0
        out.append(dict(v, dal=dal, al=al, usato=float(usato), disponibile=disp,
                        resta=max(disp - float(usato), 0), giorni=(al - oggi).days))
    return out


def salva_carta(dati: dict, vant: pd.DataFrame, documenti: list[tuple[str, bytes]], cid: int | None = None) -> int:
    campi = ["nome", "emittente", "circuito", "canone", "rinnovo", "addebito_su", "stato", "note"]
    with db.connessione() as conn:
        if cid:
            conn.execute(f"UPDATE ass_carte SET {', '.join(c + ' = ?' for c in campi)} WHERE id = ?",
                         (*[dati.get(c) for c in campi], cid))
        else:
            cid = conn.execute(f"INSERT INTO ass_carte ({', '.join(campi)}) VALUES ({', '.join('?' * len(campi))})",
                               [dati.get(c) for c in campi]).lastrowid
        if vant is not None:
            tenuti = []
            for _, r in vant.iterrows():
                if not _testo(r.get("titolo")):
                    continue
                valori = (_testo(r.get("tipo")) or "Altro", _testo(r.get("titolo")), _testo(r.get("valore")) or None,
                          None if pd.isna(r.get("importo_annuo")) else float(r["importo_annuo"]),
                          _testo(r.get("frequenza")) or None, _testo(r.get("condizioni")) or None,
                          _testo(r.get("come_usarlo")) or None,
                          r["valido_fino"].isoformat() if isinstance(r.get("valido_fino"), date) else
                          (_testo(r.get("valido_fino")) or None))
                vid = r.get("id")
                if vid is not None and not pd.isna(vid):
                    conn.execute("""UPDATE ass_vantaggi SET tipo=?, titolo=?, valore=?, importo_annuo=?, frequenza=?,
                                    condizioni=?, come_usarlo=?, valido_fino=? WHERE id=? AND carta_id=?""",
                                 (*valori, int(vid), cid))
                    tenuti.append(int(vid))
                else:
                    tenuti.append(conn.execute("""INSERT INTO ass_vantaggi (carta_id, tipo, titolo, valore,
                                  importo_annuo, frequenza, condizioni, come_usarlo, valido_fino)
                                  VALUES (?,?,?,?,?,?,?,?,?)""", (cid, *valori)).lastrowid)
            segn = ",".join(str(i) for i in tenuti) or "0"
            conn.execute(f"DELETE FROM ass_vantaggi_uso WHERE vantaggio_id IN (SELECT id FROM ass_vantaggi "
                         f"WHERE carta_id = ? AND id NOT IN ({segn}))", (cid,))
            conn.execute(f"DELETE FROM ass_vantaggi WHERE carta_id = ? AND id NOT IN ({segn})", (cid,))
        for nome, contenuto in documenti:
            cartella = CARTELLA / str(cid)
            cartella.mkdir(parents=True, exist_ok=True)
            base = re.sub(r"[^\w.\- ]", "_", nome).strip() or "documento.pdf"
            f, n = cartella / base, 1
            while f.exists():
                stem, _, ext = base.rpartition(".")
                f = cartella / (f"{stem}_{n}.{ext}" if stem else f"{base}_{n}")
                n += 1
            f.write_bytes(contenuto)
            conn.execute("INSERT INTO ass_carte_documenti (carta_id, nome, percorso) VALUES (?,?,?)",
                         (cid, nome, db.percorso_relativo(f)))
    return cid


def elimina_carta(cid: int) -> None:
    for d in db.leggi("SELECT percorso FROM ass_carte_documenti WHERE carta_id = ?", (cid,)):
        try:
            db.percorso_assoluto(d["percorso"]).unlink()
        except OSError:
            pass
    db.esegui("DELETE FROM ass_vantaggi_uso WHERE vantaggio_id IN (SELECT id FROM ass_vantaggi WHERE carta_id = ?)",
              (cid,))
    for t in ("ass_vantaggi", "ass_carte_documenti"):
        db.esegui(f"DELETE FROM {t} WHERE carta_id = ?", (cid,))
    db.esegui("DELETE FROM ass_carte WHERE id = ?", (cid,))


def normalizza(d: dict) -> dict:
    def num(x):
        try:
            if x in (None, ""):
                return None
            if isinstance(x, (int, float)):
                return float(x)
            s = str(x).replace("€", "").replace(" ", "")
            return float(s.replace(".", "").replace(",", ".") if "," in s else s)
        except ValueError:
            return None

    v = []
    for x in d.get("vantaggi") or []:
        if not isinstance(x, dict) or not _testo(x.get("titolo")):
            continue
        v.append({"tipo": x.get("tipo") if x.get("tipo") in TIPI else "Altro", "titolo": _testo(x.get("titolo")),
                  "valore": _testo(x.get("valore")), "importo_annuo": num(x.get("importo_annuo")),
                  "frequenza": x.get("frequenza") if x.get("frequenza") in FREQUENZE else None,
                  "condizioni": _testo(x.get("condizioni")), "come_usarlo": _testo(x.get("come_usarlo")),
                  "valido_fino": _d(x.get("valido_fino"))})
    return {"nome": _testo(d.get("nome")), "emittente": _testo(d.get("emittente")),
            "circuito": d.get("circuito") if d.get("circuito") in CIRCUITI else None,
            "canone": num(d.get("canone")), "vantaggi": v}


# --------------------------------------------------------------------------
# Interfaccia
# --------------------------------------------------------------------------
COLONNE = ["id", "tipo", "titolo", "valore", "importo_annuo", "frequenza", "condizioni", "come_usarlo", "valido_fino"]


def _vantaggi_df(righe: list[dict]) -> pd.DataFrame:
    df = pd.DataFrame(righe, columns=COLONNE) if righe else pd.DataFrame(columns=COLONNE)
    df["valido_fino"] = pd.to_datetime(df["valido_fino"], errors="coerce").dt.date
    df["importo_annuo"] = pd.to_numeric(df["importo_annuo"], errors="coerce")
    return df


def _modulo(bozza: dict, chiave: str, documenti: list[tuple[str, bytes]], cid: int | None = None) -> bool:
    k = f"cc_{chiave}"
    c1, c2, c3 = st.columns([2.2, 2, 1.4])
    nome = c1.text_input("Nome della carta *", bozza.get("nome") or "", key=f"{k}_nome")
    emittente = c2.text_input("Emittente", bozza.get("emittente") or "", key=f"{k}_emit")
    circ = bozza.get("circuito")
    circuito = c3.selectbox("Circuito", CIRCUITI, index=CIRCUITI.index(circ) if circ in CIRCUITI else None,
                            key=f"{k}_circ", placeholder="Scegli…")
    c1, c2, c3, c4 = st.columns([1.2, 1.4, 1.8, 1.2])
    canone = c1.number_input("Canone annuo €", min_value=0.0, step=5.0, format="%.2f", key=f"{k}_can",
                             value=float(bozza["canone"]) if bozza.get("canone") is not None else None)
    rinnovo = c2.date_input("Addebito canone", _d(bozza.get("rinnovo")), format="DD/MM/YYYY", key=f"{k}_rin",
                            help="Data in cui ogni anno viene addebitato il canone.")
    addebito = c3.text_input("Addebiti sul conto", bozza.get("addebito_su") or "", key=f"{k}_add",
                             placeholder="es. Conto Fineco")
    stato = c4.selectbox("Stato", STATI, index=STATI.index(bozza.get("stato") or "Attiva"), key=f"{k}_stato")
    note = st.text_input("Note", bozza.get("note") or "", key=f"{k}_note")
    st.markdown("**Vantaggi**")
    ed = st.data_editor(
        _vantaggi_df(bozza.get("vantaggi") or []), num_rows="dynamic", hide_index=True, width="stretch",
        key=f"{k}_vant", column_order=COLONNE[1:],
        column_config={"tipo": st.column_config.SelectboxColumn("Tipo", options=TIPI, width="small"),
                       "titolo": st.column_config.TextColumn("Vantaggio", width="medium"),
                       "valore": st.column_config.TextColumn("Cosa dà"),
                       "importo_annuo": st.column_config.NumberColumn("Credito €/anno", format="%.0f",
                                                                      help="Solo per i crediti da spendere."),
                       "frequenza": st.column_config.SelectboxColumn("Periodo", options=FREQUENZE),
                       "condizioni": st.column_config.TextColumn("Condizioni", width="large"),
                       "come_usarlo": st.column_config.TextColumn("Come usarlo", width="medium"),
                       "valido_fino": st.column_config.DateColumn("Valido fino al", format="DD/MM/YYYY")})
    if st.button("💾 Salva carta", type="primary", key=f"{k}_salva", disabled=not nome.strip()):
        salva_carta(dict(nome=nome.strip(), emittente=emittente.strip() or None, circuito=circuito, canone=canone,
                         rinnovo=rinnovo.isoformat() if rinnovo else None, addebito_su=addebito.strip() or None,
                         stato=stato, note=note.strip() or None), ed, documenti, cid)
        return True
    return False


def _crediti_html(elenco: list[dict]) -> str:
    righe = ""
    for c in elenco:
        perc = min(c["usato"] / c["disponibile"], 1) if c["disponibile"] else 0
        colore = "#b3261e" if c["resta"] > 0 and c["giorni"] <= 45 else "#1e6b2e"
        righe += (f"<tr><td><b>{html.escape(c['titolo'])}</b><br><span style='color:#666'>{html.escape(c['carta'])}"
                  f"</span></td><td style='white-space:nowrap'>{_euro(c['usato'])} di {_euro(c['disponibile'])}"
                  f"<div style='background:#eee;border-radius:4px;height:6px;margin-top:4px'>"
                  f"<div style='width:{perc * 100:.0f}%;background:#7B1E3A;height:6px;border-radius:4px'></div></div>"
                  f"</td><td style='color:{colore};font-weight:600;white-space:nowrap'>{_euro(c['resta'])}</td>"
                  f"<td style='white-space:nowrap'>entro il {_it(c['al'])}<br><span style='color:#666'>"
                  f"{c['giorni']} giorni</span></td></tr>")
    return (f"<style>.cc-t{{width:100%;border-collapse:collapse;font-size:.92rem;font-family:inherit}}"
            f".cc-t th{{text-align:left;color:#555;border-bottom:2px solid #ddd;padding:.4rem}}"
            f".cc-t td{{padding:.45rem .4rem;border-bottom:1px solid #eee;vertical-align:top}}</style>"
            f"<table class='cc-t'><tr><th>Credito</th><th>Usato</th><th>Resta</th><th>Scadenza</th></tr>"
            f"{righe}</table>")


def sezione():
    with db.connessione() as conn:
        init_db(conn)
    cr = crediti()
    urgenti = [c for c in cr if c["resta"] > 0 and c["giorni"] <= 45]
    if urgenti:
        st.warning("**Crediti in scadenza da usare:**  \n" + "  \n".join(
            f"🎁 {c['titolo']} ({c['carta']}): restano **{_euro(c['resta'])}** entro il {_it(c['al'])}"
            for c in urgenti))
    if cr:
        st.markdown("**🎁 Crediti del periodo**")
        st.html(_crediti_html(cr))

    elenco = carte(("Attiva", "Richiesta", "Chiusa"))
    for c in elenco:
        titolo = f"💳 **{c['nome']}**" + (f" · canone {_euro(c['canone'])}" if c.get("canone") else "")
        if c["stato"] != "Attiva":
            titolo += f"  ({c['stato'].lower()})"
        with st.expander(titolo):
            righe = db.leggi("SELECT * FROM ass_vantaggi WHERE carta_id = ? ORDER BY id", (c["id"],))
            mv = st.session_state.get("cc_modv", 0)
            if st.toggle("✏️ Modifica", key=f"cc_mod_{c['id']}_{mv}"):
                if _modulo(dict(c, vantaggi=righe), f"m{c['id']}_{mv}", [], c["id"]):
                    st.session_state["cc_modv"] = mv + 1
                    st.session_state["ass_flash"] = "Carta aggiornata."
                    st.rerun()
            else:
                _scheda(c, righe)
            _documenti(c)
            with st.popover("🗑️ Elimina carta"):
                st.write("Verranno eliminati la carta, i suoi vantaggi e i documenti caricati.")
                if st.button("Elimina definitivamente", type="primary", key=f"cc_del_{c['id']}"):
                    elimina_carta(c["id"])
                    st.session_state["ass_flash"] = "Carta eliminata."
                    st.rerun()
    st.divider()
    _aggiungi()


def _scheda(c: dict, righe: list[dict]):
    info = [("Emittente", c.get("emittente")), ("Circuito", c.get("circuito")),
            ("Canone", _euro(c["canone"]) + (f", addebito il {_d(c['rinnovo']).strftime('%d/%m')} di ogni anno"
                                             if _d(c.get("rinnovo")) else "") if c.get("canone") else None),
            ("Addebiti su", c.get("addebito_su")), ("Note", c.get("note"))]
    st.markdown("  \n".join(f"**{k}:** {html.escape(str(v))}" for k, v in info if v))
    if not righe:
        st.caption("Nessun vantaggio registrato: usa ✏️ Modifica o carica i documenti della carta.")
    for tipo in TIPI:
        del_tipo = [r for r in righe if (r["tipo"] or "Altro") == tipo]
        if not del_tipo:
            continue
        st.markdown(f"**{ICONE[tipo]} {tipo}**")
        for r in del_tipo:
            scad = _d(r.get("valido_fino"))
            avviso = (" ⚠️ scaduto" if scad and scad < date.today() else f" · valido fino al {_it(scad)}"
                      if scad else "")
            st.markdown(f"- **{html.escape(r['titolo'])}**" + (f" — {html.escape(r['valore'])}" if r.get("valore") else "")
                        + avviso
                        + (f"  \n  <span style='color:#666;font-size:.88em'>{html.escape(r['condizioni'])}</span>"
                           if r.get("condizioni") else "")
                        + (f"  \n  <span style='color:#666;font-size:.88em'>👉 {html.escape(r['come_usarlo'])}</span>"
                           if r.get("come_usarlo") else ""), unsafe_allow_html=True)
    credito = [r for r in righe if r.get("importo_annuo")]
    if credito:
        with st.popover("🎁 Registra un utilizzo di credito"):
            k = f"cc_uso_{c['id']}_{st.session_state.get('cc_usov', 0)}"
            scelta = st.selectbox("Credito", [r["id"] for r in credito], key=k + "_v",
                                  format_func={r["id"]: r["titolo"] for r in credito}.get)
            d = st.date_input("Data", date.today(), format="DD/MM/YYYY", key=k + "_d")
            imp = st.number_input("Importo usato €", min_value=0.0, step=5.0, format="%.2f", key=k + "_i")
            nota = st.text_input("Nota", key=k + "_n", placeholder="es. hotel a Sifnos")
            if st.button("Registra", type="primary", key=k + "_ok", disabled=imp <= 0):
                db.esegui("INSERT INTO ass_vantaggi_uso (vantaggio_id, data, importo, nota) VALUES (?,?,?,?)",
                          (scelta, d.isoformat(), imp, nota.strip() or None))
                st.session_state["cc_usov"] = st.session_state.get("cc_usov", 0) + 1
                st.session_state["ass_flash"] = "Utilizzo registrato."
                st.rerun()


def _documenti(c: dict):
    docs = db.leggi("SELECT * FROM ass_carte_documenti WHERE carta_id = ? ORDER BY id", (c["id"],))
    if docs:
        cols = st.columns(min(len(docs), 3))
        for i, d in enumerate(docs):
            f = db.percorso_assoluto(d["percorso"])
            if f.exists():
                cols[i % 3].download_button(f"📄 {d['nome']}", f.read_bytes(), file_name=d["nome"],
                                            key=f"cc_dl_{d['id']}")


def _aggiungi():
    bozza = st.session_state.get("cc_bozza")
    v = st.session_state.get("cc_v", 0)
    if bozza is None:
        st.markdown("**➕ Aggiungi una carta**")
        st.caption("Carica brochure, termini e condizioni o le pagine dei vantaggi (anche più PDF, es. la brochure "
                   "Fineco Gold World e i termini del Fast Track Mastercard): l'assistente AI ne ricava i vantaggi. "
                   "Le coperture assicurative della carta caricale invece in ➕ Carica polizza.")
        cfg = lettore.configurato()
        files = st.file_uploader("Documenti della carta (PDF)", type=["pdf"], accept_multiple_files=True,
                                 key=f"cc_files_{v}")
        c1, c2 = st.columns(2)
        if c1.button("🤖 Leggi i documenti", type="primary", disabled=not (files and cfg), key=f"cc_leggi_{v}"):
            docs = [(f.name, f.getvalue()) for f in files]
            with st.status("Leggo i documenti… (di solito 1-2 minuti)", expanded=True) as box:
                try:
                    dati = normalizza(lettore.leggi_documenti(
                        docs, ISTRUZIONI, "Estrai la carta e i suoi vantaggi nel formato richiesto.", box.write))
                except lettore.ErroreLettura as e:
                    box.update(label="Lettura non riuscita", state="error")
                    st.error(f"Lettura non riuscita: {e}")
                    return
                box.update(label="Documenti letti", state="complete")
            st.session_state["cc_bozza"], st.session_state["cc_docs"] = dati, docs
            st.rerun()
        if c2.button("✍️ Inserisci a mano", key=f"cc_mano_{v}"):
            st.session_state["cc_bozza"] = {}
            st.session_state["cc_docs"] = [(f.name, f.getvalue()) for f in files or []]
            st.rerun()
        if not cfg:
            st.caption("Per la lettura automatica serve l'assistente AI (configuralo in ➕ Carica polizza).")
        return
    docs = st.session_state.get("cc_docs", [])
    st.markdown("**➕ Nuova carta**")
    # se la carta esiste già, i vantaggi letti si aggiungono a quelli presenti
    esistente = next((c for c in carte(("Attiva", "Richiesta", "Chiusa"))
                      if bozza.get("nome") and c["nome"].lower() == bozza["nome"].lower()), None)
    if esistente:
        st.info(f"«{esistente['nome']}» c'è già: salvando, i vantaggi letti si aggiungono ai suoi.")
        vecchi = db.leggi("SELECT * FROM ass_vantaggi WHERE carta_id = ? ORDER BY id", (esistente["id"],))
        bozza = dict(esistente, vantaggi=vecchi + bozza.get("vantaggi", []))
    elif bozza:
        st.success("Ecco cosa ho letto: controlla e premi **Salva carta**.")
    if docs:
        st.caption("Documenti che verranno allegati: " + ", ".join(n for n, _ in docs))
    if _modulo(bozza, f"n{v}", docs, esistente["id"] if esistente else None):
        st.session_state["ass_flash"] = "Carta salvata."
        _annulla()
        st.rerun()
    if st.button("✖️ Annulla", key=f"cc_ann_{v}"):
        _annulla()
        st.rerun()


def _annulla():
    st.session_state.pop("cc_bozza", None)
    st.session_state.pop("cc_docs", None)
    st.session_state["cc_v"] = st.session_state.get("cc_v", 0) + 1
