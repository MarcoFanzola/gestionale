"""
Modulo - Assicurazioni, Scadenze e Carte
========================================
Fase 1: polizze e scadenziario.
- Carichi polizza e condizioni (PDF): l'assistente AI ne ricava dati e coperture, tu li controlli e salvi.
- Lo scadenziario calcola la prossima scadenza (anche dopo i rinnovi taciti) e l'ultimo giorno utile
  per inviare la disdetta.
"""
from __future__ import annotations

import calendar
import html
import re
from datetime import date, timedelta

import pandas as pd
import streamlit as st

import database as db

from . import _ass_ai as lettore
from . import _ass_carte as carte

MODULE_INFO = {
    "titolo": "Assicurazioni, Scadenze e Carte",
    "icona": "🛡️",
    "ordine": 20,
    "categorie_documenti": ["Assicurazioni", "Carte e documenti personali", "Scadenze"],
}

SCHEMA = """
CREATE TABLE IF NOT EXISTS ass_polizze (
    id               INTEGER PRIMARY KEY AUTOINCREMENT,
    compagnia        TEXT NOT NULL,
    prodotto         TEXT,
    numero           TEXT,
    tipo             TEXT DEFAULT 'Personale',
    contraente       TEXT,
    assicurati       TEXT,
    ramo             TEXT,
    premio_annuo     REAL,
    frazionamento    TEXT,
    decorrenza       TEXT,
    scadenza         TEXT,
    durata_mesi      INTEGER DEFAULT 12,
    tacito_rinnovo   INTEGER,
    preavviso_giorni INTEGER,
    modalita_disdetta TEXT,
    note             TEXT,
    stato            TEXT DEFAULT 'Attiva',
    creata           TEXT DEFAULT (datetime('now','localtime'))
);
CREATE TABLE IF NOT EXISTS ass_coperture (
    id         INTEGER PRIMARY KEY AUTOINCREMENT,
    polizza_id INTEGER NOT NULL REFERENCES ass_polizze(id) ON DELETE CASCADE,
    area       TEXT,
    garanzia   TEXT,
    massimale  TEXT,
    franchigia TEXT,
    note       TEXT
);
CREATE TABLE IF NOT EXISTS ass_documenti (
    id         INTEGER PRIMARY KEY AUTOINCREMENT,
    polizza_id INTEGER NOT NULL REFERENCES ass_polizze(id) ON DELETE CASCADE,
    nome       TEXT,
    percorso   TEXT,
    caricato   TEXT DEFAULT (datetime('now','localtime'))
);
"""

TIPI = ["Personale", "Aziendale", "Carta di credito"]
FRAZ = ["", "Annuale", "Semestrale", "Trimestrale", "Mensile", "Unico"]
STATI = ["Attiva", "Disdetta inviata", "Chiusa"]
SEZIONI = ["📅 Scadenziario", "🧩 Coperture", "📄 Polizze", "💳 Carte", "➕ Carica polizza"]
CARTELLA = db.ARCHIVIO_DIR / "polizze"
AVVISO_GIORNI = 60          # da quanti giorni prima del termine di disdetta mostrare l'avviso


def init_db(conn):
    conn.executescript(SCHEMA)
    carte.init_db(conn)


# --------------------------------------------------------------------------
# Calcoli dello scadenziario
# --------------------------------------------------------------------------
def _piu_mesi(d: date, mesi: int) -> date:
    m = d.month - 1 + mesi
    a, m = d.year + m // 12, m % 12 + 1
    return date(a, m, min(d.day, calendar.monthrange(a, m)[1]))


def _data(x) -> date | None:
    try:
        return date.fromisoformat(str(x)[:10]) if x else None
    except ValueError:
        return None


def scadenziario(polizze: list[dict], oggi: date | None = None) -> list[dict]:
    """Per ogni polizza: prossima scadenza, ultimo giorno per disdire, stato e messaggio."""
    oggi = oggi or date.today()
    righe = []
    for p in polizze:
        scad, durata = _data(p.get("scadenza")), int(p.get("durata_mesi") or 12)
        tacito, preavviso = bool(p.get("tacito_rinnovo")), p.get("preavviso_giorni")
        r = dict(p, prossima=None, termine=None, giorni=None, livello=9, messaggio="")
        if p.get("stato") == "Chiusa":
            continue
        if scad and tacito and durata > 0:
            while scad < oggi:
                scad = _piu_mesi(scad, durata)
        r["prossima"] = scad
        if p.get("stato") == "Disdetta inviata":
            r.update(livello=5, messaggio=f"Disdetta inviata: la copertura cessa il {_it(scad)}" if scad
                     else "Disdetta inviata")
        elif p.get("tipo") != "Personale":
            chi = "dall'azienda" if p.get("tipo") == "Aziendale" else "con la carta"
            r.update(livello=6, messaggio=f"Gestita {chi}: nessuna disdetta da inviare")
        elif not scad:
            r.update(livello=4, messaggio="Manca la data di scadenza: completala in 📄 Polizze")
        elif not tacito:
            g = (scad - oggi).days
            r.update(giorni=g, livello=1 if g <= 30 else 2 if g <= AVVISO_GIORNI else 3,
                     messaggio=f"Non si rinnova da sola: scade il {_it(scad)}" if g >= 0 else
                     f"Scaduta il {_it(scad)}")
        else:
            prev = int(preavviso or 0)
            termine = scad - timedelta(days=prev)
            if termine < oggi:                       # troppo tardi per questa scadenza: vale la successiva
                scad_succ = _piu_mesi(scad, durata)
                termine = scad_succ - timedelta(days=prev)
                r["messaggio"] = (f"Si rinnova il {_it(scad)} (termine di disdetta già passato). "
                                  f"Prossima possibilità: entro il {_it(termine)}")
            else:
                r["messaggio"] = (f"Per non rinnovarla invia la disdetta entro il {_it(termine)}"
                                  if prev else f"Si rinnova il {_it(scad)}: preavviso di disdetta non indicato")
            g = (termine - oggi).days
            r.update(termine=termine, giorni=g, livello=1 if g <= 30 else 2 if g <= AVVISO_GIORNI else 3)
        righe.append(r)
    return sorted(righe, key=lambda r: (r["livello"], r["giorni"] if r["giorni"] is not None else 99999))


def _it(d: date | None) -> str:
    return d.strftime("%d/%m/%Y") if d else "—"


def _euro(x) -> str:
    if x is None or pd.isna(x):
        return "—"
    return f"{x:,.2f} €".replace(",", "X").replace(".", ",").replace("X", ".")


def polizze(stato: str | None = None) -> list[dict]:
    if stato:
        return db.leggi("SELECT * FROM ass_polizze WHERE stato = ? ORDER BY compagnia, prodotto", (stato,))
    return db.leggi("SELECT * FROM ass_polizze ORDER BY stato = 'Chiusa', compagnia, prodotto")


def avvisi(oggi: date | None = None) -> list[dict]:
    """Polizze che richiedono attenzione (usato anche fuori dal modulo)."""
    try:
        return [r for r in scadenziario(polizze(), oggi) if r["livello"] <= 2]
    except Exception:
        return []


# --------------------------------------------------------------------------
# Salvataggio
# --------------------------------------------------------------------------
CAMPI = ["compagnia", "prodotto", "numero", "tipo", "contraente", "assicurati", "ramo", "premio_annuo",
         "frazionamento", "decorrenza", "scadenza", "durata_mesi", "tacito_rinnovo", "preavviso_giorni",
         "modalita_disdetta", "note", "stato"]


def salva_polizza(dati: dict, coperture: pd.DataFrame, documenti: list[tuple[str, bytes]],
                  polizza_id: int | None = None) -> int:
    valori = [dati.get(c) for c in CAMPI]
    with db.connessione() as conn:
        if polizza_id:
            conn.execute(f"UPDATE ass_polizze SET {', '.join(c + ' = ?' for c in CAMPI)} WHERE id = ?",
                         (*valori, polizza_id))
            conn.execute("DELETE FROM ass_coperture WHERE polizza_id = ?", (polizza_id,))
        else:
            polizza_id = conn.execute(f"INSERT INTO ass_polizze ({', '.join(CAMPI)}) VALUES "
                                      f"({', '.join('?' * len(CAMPI))})", valori).lastrowid
        for _, c in coperture.iterrows():
            if str(c.get("garanzia") or "").strip():
                conn.execute("INSERT INTO ass_coperture (polizza_id, area, garanzia, massimale, franchigia, note) "
                             "VALUES (?,?,?,?,?,?)", (polizza_id, *[_pulito(c.get(k)) for k in
                                                                   ("area", "garanzia", "massimale",
                                                                    "franchigia", "note")]))
        for nome, contenuto in documenti:
            cartella = CARTELLA / str(polizza_id)
            cartella.mkdir(parents=True, exist_ok=True)
            base = re.sub(r"[^\w.\- ]", "_", nome).strip() or "documento.pdf"
            f = cartella / base
            n = 1
            while f.exists():
                f = cartella / f"{Path_stem(base)}_{n}{Path_suffix(base)}"
                n += 1
            f.write_bytes(contenuto)
            conn.execute("INSERT INTO ass_documenti (polizza_id, nome, percorso) VALUES (?,?,?)",
                         (polizza_id, nome, db.percorso_relativo(f)))
    return polizza_id


def Path_stem(nome: str) -> str:
    return nome.rsplit(".", 1)[0] if "." in nome else nome


def Path_suffix(nome: str) -> str:
    return "." + nome.rsplit(".", 1)[1] if "." in nome else ""


def _pulito(x):
    if x is None or (isinstance(x, float) and pd.isna(x)):
        return None
    s = str(x).strip()
    return s or None


def elimina_polizza(pid: int) -> None:
    for d in db.leggi("SELECT percorso FROM ass_documenti WHERE polizza_id = ?", (pid,)):
        try:
            db.percorso_assoluto(d["percorso"]).unlink()
        except OSError:
            pass
    db.esegui("DELETE FROM ass_coperture WHERE polizza_id = ?", (pid,))
    db.esegui("DELETE FROM ass_documenti WHERE polizza_id = ?", (pid,))
    db.esegui("DELETE FROM ass_polizze WHERE id = ?", (pid,))


# --------------------------------------------------------------------------
# Interfaccia: modulo di revisione (nuova polizza o modifica)
# --------------------------------------------------------------------------
def _coperture_df(righe: list[dict]) -> pd.DataFrame:
    cols = ["area", "garanzia", "massimale", "franchigia", "note"]
    return pd.DataFrame(righe, columns=cols) if righe else pd.DataFrame(columns=cols)


def _modulo(bozza: dict, chiave: str, documenti: list[tuple[str, bytes]], polizza_id: int | None = None):
    """Mostra i campi modificabili. Ritorna True se l'utente ha salvato."""
    k = f"ass_{chiave}"
    c1, c2, c3 = st.columns([2, 2, 1.3])
    compagnia = c1.text_input("Compagnia *", bozza.get("compagnia") or "", key=f"{k}_comp")
    prodotto = c2.text_input("Prodotto / piano", bozza.get("prodotto") or "", key=f"{k}_prod")
    numero = c3.text_input("Numero polizza", bozza.get("numero") or "", key=f"{k}_num")
    c1, c2, c3, c4 = st.columns([1.3, 2, 2, 1.7])
    tipo = c1.selectbox("Tipo", TIPI, index=TIPI.index(bozza.get("tipo") or "Personale"), key=f"{k}_tipo")
    contraente = c2.text_input("Contraente", bozza.get("contraente") or "", key=f"{k}_contr")
    assicurati = c3.text_input("Assicurati", bozza.get("assicurati") or "", key=f"{k}_assic")
    ramo = c4.text_input("Ramo", bozza.get("ramo") or "", key=f"{k}_ramo")
    c1, c2, c3, c4 = st.columns(4)
    premio = c1.number_input("Premio annuo (€)", min_value=0.0, step=10.0, format="%.2f",
                             value=float(bozza["premio_annuo"]) if bozza.get("premio_annuo") is not None else None,
                             key=f"{k}_premio")
    fr = bozza.get("frazionamento") or ""
    frazionamento = c2.selectbox("Frazionamento", FRAZ, index=FRAZ.index(fr) if fr in FRAZ else 0, key=f"{k}_fraz")
    decorrenza = c3.date_input("Decorrenza", _data(bozza.get("decorrenza")), format="DD/MM/YYYY",
                               min_value=date(1990, 1, 1), max_value=date(2100, 1, 1), key=f"{k}_dec")
    scadenza = c4.date_input("Scadenza (prossima o ultima nota)", _data(bozza.get("scadenza")),
                             format="DD/MM/YYYY", min_value=date(1990, 1, 1), max_value=date(2100, 1, 1),
                             key=f"{k}_scad")
    c1, c2, c3, c4 = st.columns(4)
    tac = bozza.get("tacito_rinnovo")
    opz_tac = ["Sì", "No", "Non indicato"]
    tacito = c1.selectbox("Tacito rinnovo", opz_tac, index=0 if tac else 1 if tac is False or tac == 0 else 2,
                          key=f"{k}_tac")
    durata = c2.number_input("Durata di ogni rinnovo (mesi)", min_value=1, max_value=120, step=1,
                             value=int(bozza.get("durata_mesi") or 12), key=f"{k}_dur")
    preavviso = c3.number_input("Preavviso disdetta (giorni)", min_value=0, max_value=365, step=15,
                                value=int(bozza["preavviso_giorni"]) if bozza.get("preavviso_giorni") else None,
                                key=f"{k}_prev")
    stato = c4.selectbox("Stato", STATI, index=STATI.index(bozza.get("stato") or "Attiva"), key=f"{k}_stato")
    modalita = st.text_input("Come inviare la disdetta", bozza.get("modalita_disdetta") or "", key=f"{k}_mod")
    note = st.text_area("Note", bozza.get("note") or "", height=80, key=f"{k}_note")
    st.markdown("**Coperture**")
    coperture = st.data_editor(
        _coperture_df(bozza.get("coperture") or []), num_rows="dynamic", hide_index=True,
        width="stretch", key=f"{k}_cop",
        column_config={"area": st.column_config.SelectboxColumn("Area", options=lettore.AREE, width="medium"),
                       "garanzia": st.column_config.TextColumn("Garanzia", width="medium"),
                       "massimale": st.column_config.TextColumn("Massimale"),
                       "franchigia": st.column_config.TextColumn("Franchigia"),
                       "note": st.column_config.TextColumn("Condizioni", width="large")})
    if st.button("💾 Salva polizza", type="primary", key=f"{k}_salva", disabled=not compagnia.strip()):
        dati = dict(compagnia=compagnia.strip(), prodotto=prodotto.strip(), numero=numero.strip(), tipo=tipo,
                    contraente=contraente.strip(), assicurati=assicurati.strip(), ramo=ramo.strip(),
                    premio_annuo=premio, frazionamento=frazionamento or None,
                    decorrenza=decorrenza.isoformat() if decorrenza else None,
                    scadenza=scadenza.isoformat() if scadenza else None, durata_mesi=int(durata),
                    tacito_rinnovo={"Sì": 1, "No": 0}.get(tacito), preavviso_giorni=preavviso,
                    modalita_disdetta=modalita.strip() or None, note=note.strip() or None, stato=stato)
        salva_polizza(dati, coperture, documenti, polizza_id)
        return True
    return False


# --------------------------------------------------------------------------
# Sezioni
# --------------------------------------------------------------------------
COLORI = {1: ("#fdecea", "#b3261e", "🔴"), 2: ("#fff4e0", "#8a5300", "🟠"), 3: ("#eef7ee", "#1e6b2e", "🟢"),
          4: ("#f4f4f4", "#555", "⚪"), 5: ("#f4f4f4", "#555", "✉️"), 6: ("#eef3fb", "#2a4a7f", "🏢")}


def sezione_scadenziario():
    righe = scadenziario(polizze())
    if not righe:
        st.info("Nessuna polizza ancora: caricala da **➕ Carica polizza**.")
        return
    urgenti = [r for r in righe if r["livello"] <= 2]
    if urgenti:
        st.warning("**Da fare a breve:**  \n" + "  \n".join(
            f"{COLORI[r['livello']][2]} **{r['compagnia']}** {r.get('prodotto') or ''} — {r['messaggio']}"
            + (f" (tra {r['giorni']} giorni)" if r["giorni"] is not None and r["giorni"] >= 0 else "")
            for r in urgenti))
    else:
        st.success(f"Nessuna disdetta o scadenza nei prossimi {AVVISO_GIORNI} giorni.")
    personali = [r for r in righe if r.get("tipo") == "Personale" and r.get("premio_annuo")]
    if personali:
        c1, c2 = st.columns(2)
        c1.metric("Premi annui delle polizze personali", _euro(sum(r["premio_annuo"] for r in personali)))
        c2.metric("Polizze attive", len(righe))

    corpo = ""
    for r in righe:
        sfondo, colore, icona = COLORI[r["livello"]]
        giorni = ("" if r["giorni"] is None else "scaduto" if r["giorni"] < 0
                  else "oggi" if r["giorni"] == 0 else f"{r['giorni']} gg")
        corpo += (f"<tr style='background:{sfondo}'><td>{icona}</td>"
                  f"<td><b>{html.escape(r['compagnia'])}</b><br><span style='color:#666'>"
                  f"{html.escape(r.get('prodotto') or '')}</span></td>"
                  f"<td>{html.escape(r.get('tipo') or '')}</td>"
                  f"<td style='text-align:right;white-space:nowrap'>{_euro(r.get('premio_annuo'))}</td>"
                  f"<td style='white-space:nowrap'>{_it(r['prossima'])}</td>"
                  f"<td style='white-space:nowrap'><b>{_it(r['termine'])}</b></td>"
                  f"<td style='color:{colore};font-weight:600'>{giorni}</td>"
                  f"<td>{html.escape(r['messaggio'])}"
                  + (f"<br><span style='color:#666;font-size:.85em'>✉️ {html.escape(r['modalita_disdetta'])}</span>"
                     if r.get("modalita_disdetta") and r.get("tipo") == "Personale" else "") + "</td></tr>")
    st.html(f"""<style>
      .ass-t {{ width:100%; border-collapse:collapse; font-size:.92rem; font-family:inherit }}
      .ass-t th {{ text-align:left; color:#555; font-weight:600; border-bottom:2px solid #ddd; padding:.45rem }}
      .ass-t td {{ padding:.5rem .45rem; border-bottom:1px solid #eee; vertical-align:top }}
    </style>
    <table class='ass-t'><tr><th></th><th>Polizza</th><th>Tipo</th><th style='text-align:right'>Premio annuo</th>
    <th>Prossima scadenza</th><th>Disdetta entro</th><th>Mancano</th><th>Cosa fare</th></tr>{corpo}</table>""")
    st.caption("Le date tengono conto dei rinnovi taciti: se il termine per disdire è già passato, "
               "lo scadenziario mostra quello del rinnovo successivo.")


# --------------------------------------------------------------------------
# Mappa delle coperture
# --------------------------------------------------------------------------
# Garanzie "a somma fissa": l'indennizzo è un importo stabilito, quindi più polizze si sommano.
CUMULABILI = {"Infortuni", "Invalidità permanente", "Caso morte (vita)", "Malattie gravi",
              "Diaria e inabilità temporanea", "Viaggio: infortuni in viaggio",
              "Long Term Care / non autosufficienza", "Previdenza"}
# Aree da tenere d'occhio: se mancano, lo segnaliamo come "scoperto".
ESSENZIALI = ["Rimborso spese mediche", "Ricovero e interventi", "Infortuni", "Invalidità permanente",
              "Caso morte (vita)", "RC privata / capofamiglia", "Tutela legale", "Casa e abitazione",
              "Viaggio: spese mediche all'estero", "Viaggio: annullamento", "Viaggio: bagaglio",
              "Long Term Care / non autosufficienza"]
ICONE_TIPO = {"Personale": "👤", "Aziendale": "🏢", "Carta di credito": "💳"}


def mappa_coperture() -> pd.DataFrame:
    return db.leggi_df(
        "SELECT c.area, c.garanzia, c.massimale, c.franchigia, c.note, p.id AS polizza_id, p.compagnia, "
        "p.prodotto, p.tipo, p.stato FROM ass_coperture c JOIN ass_polizze p ON p.id = c.polizza_id "
        "WHERE p.stato != 'Chiusa' ORDER BY c.area, p.compagnia")


def _nome_polizza(r) -> str:
    prodotto = (r.get("prodotto") or "").strip()
    return f"{r['compagnia']}" + (f" · {prodotto}" if prodotto else "")


def sezione_coperture():
    df = mappa_coperture()
    if df.empty:
        st.info("Nessuna copertura ancora: carica le polizze da **➕ Carica polizza**.")
        return
    df = df.fillna("")
    ordine = {a: i for i, a in enumerate(lettore.AREE)}
    aree = sorted(df["area"].unique(), key=lambda a: ordine.get(a, 999))
    npol = df.groupby("area")["polizza_id"].nunique()
    doppie = [a for a in aree if npol[a] > 1]
    scoperte = [a for a in ESSENZIALI if a not in aree]

    c1, c2, c3 = st.columns(3)
    c1.metric("Aree coperte", len(aree))
    c2.metric("Con più polizze", len(doppie))
    c3.metric("Aree importanti scoperte", len(scoperte))

    solo_doppie = st.toggle("Mostra solo le aree coperte da più polizze", key="ass_solo_doppie")
    corpo = ""
    for a in aree:
        if solo_doppie and a not in doppie:
            continue
        righe = df[df["area"] == a]
        n = npol[a]
        if n > 1 and a in CUMULABILI:
            sfondo, stato = "#eef7ee", (f"<b style='color:#1e6b2e'>🟢 Copertura multipla ({n} polizze): si somma</b><br>"
                                        "<span class='ass-nota'>Indennizzo a somma fissa: in caso di sinistro "
                                        "ricevi l'importo da ciascuna polizza.</span>")
        elif n > 1:
            altre, tutte = ("l'altra", "entrambe") if n == 2 else ("le altre", f"tutte e {n}")
            sfondo, stato = "#fff4e0", (f"<b style='color:#8a5300'>🟠 Copertura multipla ({n} polizze): non si somma</b><br>"
                                        "<span class='ass-nota'>Rimborso del danno o della spesa: non ricevi "
                                        f"più del costo sostenuto. Puoi chiedere a una polizza e usare {altre} per "
                                        f"franchigie e scoperti. Valuta se ti servono {tutte}.</span>")
        else:
            sfondo, stato = "#ffffff", "<span style='color:#555'>Una polizza</span>"
        chi = ""
        for _, r in righe.iterrows():
            dettagli = " · ".join(x for x in (
                f"<b>{html.escape(r['massimale'])}</b>" if r["massimale"] else "",
                f"franchigia {html.escape(r['franchigia'])}" if r["franchigia"] else "") if x)
            chi += (f"<div class='ass-pol'>{ICONE_TIPO.get(r['tipo'], '')} <b>{html.escape(_nome_polizza(r))}</b>"
                    f"{' (disdetta inviata)' if r['stato'] == 'Disdetta inviata' else ''}<br>"
                    f"{html.escape(r['garanzia'])}{' — ' + dettagli if dettagli else ''}"
                    + (f"<br><span class='ass-nota'>{html.escape(r['note'])}</span>" if r["note"] else "")
                    + "</div>")
        corpo += (f"<tr style='background:{sfondo}'><td><b>{html.escape(a)}</b></td>"
                  f"<td>{chi}</td><td>{stato}</td></tr>")
    st.html(f"""<style>
      .ass-t {{ width:100%; border-collapse:collapse; font-size:.92rem; font-family:inherit }}
      .ass-t th {{ text-align:left; color:#555; font-weight:600; border-bottom:2px solid #ddd; padding:.45rem }}
      .ass-t td {{ padding:.55rem .45rem; border-bottom:1px solid #e6e6e6; vertical-align:top }}
      .ass-pol {{ margin-bottom:.45rem }} .ass-pol:last-child {{ margin-bottom:0 }}
      .ass-nota {{ color:#666; font-size:.85em }}
    </style>
    <table class='ass-t'><tr><th style='width:20%'>Area</th><th>Chi ti copre</th><th style='width:26%'>Sovrapposizione</th></tr>
    {corpo}</table>""")
    st.caption("👤 polizza personale · 🏢 aziendale · 💳 carta di credito. Con più polizze sullo stesso rischio, "
               "in caso di sinistro va comunicato a ciascuna compagnia che esistono le altre.")
    if scoperte:
        st.markdown("**Aree importanti senza copertura**")
        st.warning(" · ".join(scoperte) + "  \nNon è detto che ti servano tutte: è solo un promemoria da valutare.")


def sezione_polizze():
    elenco = polizze()
    if not elenco:
        st.info("Nessuna polizza ancora: caricala da **➕ Carica polizza**.")
        return
    filtro = st.segmented_control("Mostra", ["Tutte", *TIPI], default="Tutte", key="ass_filtro")
    for p in elenco:
        if filtro not in (None, "Tutte") and p["tipo"] != filtro:
            continue
        titolo = f"**{p['compagnia']}** · {p.get('prodotto') or p.get('ramo') or ''}"
        if p["stato"] != "Attiva":
            titolo += f"  ({p['stato'].lower()})"
        with st.expander(titolo):
            mv = st.session_state.get("ass_modv", 0)
            modifica = st.toggle("✏️ Modifica", key=f"ass_mod_{p['id']}_{mv}")
            cop = db.leggi("SELECT area, garanzia, massimale, franchigia, note FROM ass_coperture "
                           "WHERE polizza_id = ? ORDER BY id", (p["id"],))
            if modifica:
                if _modulo(dict(p, coperture=cop), f"m{p['id']}", [], p["id"]):
                    st.session_state["ass_modv"] = mv + 1
                    st.session_state["ass_flash"] = "Polizza aggiornata."
                    st.rerun()
            else:
                _scheda(p, cop)
            docs = db.leggi("SELECT * FROM ass_documenti WHERE polizza_id = ? ORDER BY id", (p["id"],))
            nuovi = st.file_uploader("Aggiungi documenti (PDF)", type=["pdf"], accept_multiple_files=True,
                                     key=f"ass_up_{p['id']}_{st.session_state.get('ass_upv', 0)}")
            if nuovi and st.button("📎 Allega", key=f"ass_all_{p['id']}"):
                salva_polizza(p, pd.DataFrame(cop), [(f.name, f.getvalue()) for f in nuovi], p["id"])
                st.session_state["ass_upv"] = st.session_state.get("ass_upv", 0) + 1
                st.rerun()
            if docs:
                cols = st.columns(min(len(docs), 3))
                for i, d in enumerate(docs):
                    f = db.percorso_assoluto(d["percorso"])
                    if f.exists():
                        cols[i % 3].download_button(f"📄 {d['nome']}", f.read_bytes(), file_name=d["nome"],
                                                    mime="application/pdf", key=f"ass_dl_{d['id']}")
            with st.popover("🗑️ Elimina polizza"):
                st.write("La polizza, le sue coperture e i documenti caricati verranno eliminati.")
                if st.button("Elimina definitivamente", key=f"ass_del_{p['id']}", type="primary"):
                    elimina_polizza(p["id"])
                    st.session_state["ass_flash"] = "Polizza eliminata."
                    st.rerun()


def _scheda(p: dict, cop: list[dict]):
    rinnovo = {1: "con tacito rinnovo", 0: "senza tacito rinnovo"}.get(p.get("tacito_rinnovo"), "rinnovo non indicato")
    righe = [
        ("Tipo", p.get("tipo")), ("Numero", p.get("numero")), ("Ramo", p.get("ramo")),
        ("Contraente", p.get("contraente")), ("Assicurati", p.get("assicurati")),
        ("Premio annuo", _euro(p.get("premio_annuo")) + (f" ({p['frazionamento'].lower()})"
                                                         if p.get("frazionamento") else "")),
        ("Periodo", " · ".join(x for x in (f"dal {_it(_data(p['decorrenza']))}" if p.get("decorrenza") else "",
                                           f"scadenza {_it(_data(p['scadenza']))}" if p.get("scadenza") else "",
                                           rinnovo) if x)),
        ("Disdetta", (f"{p['preavviso_giorni']} giorni prima della scadenza" if p.get("preavviso_giorni") else "—")
         + (f" · {p['modalita_disdetta']}" if p.get("modalita_disdetta") else "")),
    ]
    st.markdown("  \n".join(f"**{k}:** {html.escape(str(v))}" for k, v in righe if v not in (None, "", "—")))
    if p.get("note"):
        st.info(p["note"])
    if cop:
        st.dataframe(pd.DataFrame(cop).fillna("").rename(columns={"area": "Area", "garanzia": "Garanzia",
                                                       "massimale": "Massimale", "franchigia": "Franchigia",
                                                       "note": "Condizioni"}),
                     hide_index=True, width="stretch")


def sezione_carica():
    cfg = lettore.configurato()
    v = st.session_state.get("ass_v", 0)
    bozza = st.session_state.get("ass_bozza")
    if bozza is None:
        st.markdown("Carica la **polizza** e, se li hai, le **condizioni** o l'**informativa** della stessa "
                    "copertura (anche più PDF insieme). L'assistente AI legge i documenti e compila i dati: "
                    "tu li controlli prima di salvare.")
        if not cfg:
            st.warning("Per la lettura automatica serve l'assistente AI: configuralo qui sotto "
                       "(lo stesso usato dalla Cantina).")
            from . import mod_assistente as ai
            ai._impostazioni(ai.leggi_config(), aperto=True)
        else:
            forn = "Claude" if cfg.get("fornitore") == "anthropic" else "Gemini"
            st.caption(f"I documenti vengono inviati a {forn} solo per la lettura.")
        files = st.file_uploader("Documenti della polizza (PDF)", type=["pdf"], accept_multiple_files=True,
                                 key=f"ass_files_{v}")
        c1, c2 = st.columns([1, 1])
        if c1.button("🤖 Leggi i documenti", type="primary", disabled=not (files and cfg), key="ass_leggi"):
            documenti = [(f.name, f.getvalue()) for f in files]
            with st.status("Leggo i documenti… (di solito 1-2 minuti, al massimo circa 3)", expanded=True) as box:
                try:
                    dati = lettore.leggi_polizza(documenti, avanzamento=box.write)
                except lettore.ErroreLettura as e:
                    box.update(label="Lettura non riuscita", state="error")
                    st.error(f"Lettura non riuscita: {e}")
                    return
                box.update(label="Documenti letti", state="complete")
            st.session_state["ass_bozza"] = dati
            st.session_state["ass_docs"] = documenti
            st.rerun()
        if c2.button("✍️ Inserisci a mano", key="ass_mano"):
            st.session_state["ass_bozza"] = {}
            st.session_state["ass_docs"] = [(f.name, f.getvalue()) for f in files or []]
            st.rerun()
        return

    documenti = st.session_state.get("ass_docs", [])
    if bozza:
        st.success("Ecco cosa ho letto. Controlla i dati (soprattutto date e preavviso) e premi **Salva polizza**.")
    if documenti:
        st.caption("Documenti che verranno allegati: " + ", ".join(n for n, _ in documenti))
    if _modulo(bozza, f"n{v}", documenti):
        st.session_state["ass_flash"] = "Polizza salvata: la trovi nello 📅 Scadenziario e in 📄 Polizze."
        _annulla()
        st.rerun()
    if st.button("✖️ Annulla", key=f"ass_ann_{v}"):
        _annulla()
        st.rerun()


def _annulla():
    st.session_state.pop("ass_bozza", None)
    st.session_state.pop("ass_docs", None)
    st.session_state["ass_v"] = st.session_state.get("ass_v", 0) + 1


def render():
    with db.connessione() as conn:
        init_db(conn)
    st.title(f"{MODULE_INFO['icona']} {MODULE_INFO['titolo']}")
    if msg := st.session_state.pop("ass_flash", None):
        st.toast(msg, icon="✅")
    if st.session_state.get("ass_sezione") not in (None, *SEZIONI):
        st.session_state.pop("ass_sezione")
    sezione = st.radio("Sezione", SEZIONI, horizontal=True, key="ass_sezione", label_visibility="collapsed")
    st.divider()
    {"📅 Scadenziario": sezione_scadenziario, "🧩 Coperture": sezione_coperture, "📄 Polizze": sezione_polizze, "💳 Carte": carte.sezione,
     "➕ Carica polizza": sezione_carica}[sezione]()
