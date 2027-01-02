"""
Modulo - Salute
===============
- Analisi del sangue: riepilogo di tutti i prelievi (righe = esami, colonne = date bloccate in alto), filtri,
  andamento nel tempo, lettura dei referti PDF, export PDF (A4/A3 a pagina piena) ed Excel.
- Documenti: archivio per categorie (controlli medici, prevenzione FASI, visite sportive, …).
"""
from __future__ import annotations

import html
import json
import re
import shutil
import zipfile
from datetime import date

import altair as alt
import pandas as pd
import streamlit as st

import database as db

from . import _sal_dati as S
from . import _sal_export as X

MODULE_INFO = {
    "titolo": "Salute",
    "icona": "🩺",
    "ordine": 25,                      # subito dopo Assicurazioni, Scadenze e Carte
    "categorie_documenti": ["Salute"],
}

SCHEMA_DOC = """
CREATE TABLE IF NOT EXISTS sal_documenti (
    id         INTEGER PRIMARY KEY AUTOINCREMENT,
    categoria  TEXT,
    data       TEXT,
    titolo     TEXT,
    struttura  TEXT,
    note       TEXT,
    nome_file  TEXT,
    percorso   TEXT,
    caricato   TEXT DEFAULT (datetime('now','localtime'))
);
"""
CATEGORIE = ["Controlli medici", "Prevenzione FASI", "Visite sportive", "Composizione corporea",
             "Esami strumentali (ecografie, RX, ECG…)", "Visite specialistiche", "Vaccinazioni",
             "Prescrizioni e terapie", "Altri referti", "Altro"]
CARTELLA_DOC = db.ARCHIVIO_DIR / "salute" / "documenti"


def init_db(conn):
    S.init_db(conn)
    conn.executescript(SCHEMA_DOC)


def _it(d) -> str:
    try:
        return date.fromisoformat(str(d)[:10]).strftime("%d/%m/%Y")
    except ValueError:
        return "—"


# --------------------------------------------------------------------------
# Analisi del sangue: riepilogo
# --------------------------------------------------------------------------
def _tabella_html(righe: list[dict], date_sel: list[str]) -> str:
    testa = "".join(f"<th>{date.fromisoformat(d).strftime('%d/%m/%y')}</th>" for d in date_sel)
    corpo = ""
    for r in righe:
        if r["tipo"] == "gruppo":
            corpo += (f"<tr class='sg'><td class='c1'>{html.escape(r['nome'].upper())}</td><td class='c2'></td>"
                      f"<td colspan='{len(date_sel)}'></td></tr>")
            continue
        celle = ""
        for d in date_sel:
            testo, fuori = r["valori"].get(d, ("", False))
            celle += f"<td class='{'fr' if fuori else ''}'>{html.escape(testo)}</td>"
        tit = f" title='Riferimento: {html.escape(r['rif'])}'" if r.get("rif") else ""
        corpo += (f"<tr><td class='c1'{tit}>{html.escape(r['nome'])}</td>"
                  f"<td class='c2'>{html.escape(r['unita'])}</td>{celle}</tr>")
    return f"""<style>
      .sal-box {{ max-height: 72vh; overflow: auto; border: 1px solid #dde1ea; border-radius: .5rem }}
      .sal {{ border-collapse: separate; border-spacing: 0; font-size: .8rem; font-family: inherit; white-space: nowrap }}
      .sal th, .sal td {{ padding: .22rem .5rem; border-bottom: 1px solid #eceef3; border-right: 1px solid #f1f2f6;
                          text-align: center }}
      .sal thead th {{ position: sticky; top: 0; z-index: 3; background: #1b2440; color: #fff; font-weight: 600 }}
      .sal .c1 {{ position: sticky; left: 0; z-index: 2; background: #fff; text-align: left; box-sizing: border-box;
                  width: 15rem; min-width: 15rem; max-width: 15rem; overflow: hidden; text-overflow: ellipsis }}
      .sal .c2 {{ position: sticky; left: 15rem; z-index: 2; background: #fff; text-align: left; color: #666;
                  box-sizing: border-box; width: 6.5rem; min-width: 6.5rem; max-width: 6.5rem;
                  box-shadow: 2px 0 0 #dde1ea }}
      @media (max-width: 640px) {{
        .sal .c1 {{ width: 9.5rem; min-width: 9.5rem; max-width: 9.5rem }}
        .sal .c2 {{ left: 9.5rem; width: 4.8rem; min-width: 4.8rem; max-width: 4.8rem }} }}
      .sal thead .c1, .sal thead .c2 {{ z-index: 4; background: #1b2440; color: #fff }}
      .sal tr.sg td {{ background: #eef1f7; color: #1b2440; font-weight: 700; font-size: .74rem; text-align: left }}
      .sal tr:hover td:not(.c1):not(.c2) {{ background: #faf4f6 }}
      .sal td.fr {{ color: #b3261e; font-weight: 700 }}
    </style><div class='sal-box'><table class='sal'><thead><tr><th class='c1'>Analisi</th><th class='c2'>U.M.</th>
    {testa}</tr></thead><tbody>{corpo}</tbody></table></div>"""


def _filtri(esami_df: pd.DataFrame, pr: pd.DataFrame, chiave: str):
    gruppi = [g for g in S.ORDINE_GRUPPI if g in set(esami_df["gruppo"].fillna("Altro"))]
    c1, c2 = st.columns([2, 3])
    scelti_g = c1.multiselect("Gruppi", gruppi, placeholder="Tutti i gruppi", key=f"{chiave}_g")
    disponibili = esami_df[esami_df["gruppo"].isin(scelti_g)] if scelti_g else esami_df
    etich = {int(r["id"]): f"{r['nome']} ({r['unita']})" if r["unita"] else r["nome"]
             for _, r in S.ordina(disponibili).iterrows()}
    scelti_e = c2.multiselect("Esami", list(etich), format_func=etich.get, placeholder="Tutti gli esami dei gruppi",
                              key=f"{chiave}_e")
    date_tutte = pr["data"].tolist()
    c1, c2, c3 = st.columns([2.4, 1.5, 1.6], vertical_alignment="bottom")
    if len(date_tutte) > 1:
        dal, al = c1.select_slider("Periodo", options=date_tutte, value=(date_tutte[0], date_tutte[-1]),
                                   format_func=lambda d: date.fromisoformat(d).strftime("%d/%m/%y"),
                                   key=f"{chiave}_p")
    else:
        dal = al = date_tutte[0]
    vuote = c2.toggle("Nascondi date vuote", True, key=f"{chiave}_v",
                      help="Nasconde le date in cui non c'è nessuno degli esami scelti.")
    recenti = c3.toggle("Più recenti a sinistra", False, key=f"{chiave}_r")
    sel = disponibili[disponibili["id"].isin(scelti_e)] if scelti_e else disponibili
    date_sel = [d for d in date_tutte if dal <= d <= al]
    return sel, date_sel, vuote, recenti


def sezione_riepilogo():
    es, pr, ris = S.esami(), S.prelievi(), S.risultati()
    if es.empty or pr.empty:
        st.info("Nessuna analisi ancora: importa il tuo riepilogo Excel o carica un referto da **➕ Nuovo referto**.")
        return
    sel, date_sel, vuote, recenti = _filtri(es, pr, "sal_f")
    if vuote:
        presenti = set(ris[ris["esame_id"].isin(sel["id"])]["data"])
        date_sel = [d for d in date_sel if d in presenti]
    if not date_sel or sel.empty:
        st.warning("Nessun valore per questa selezione.")
        return
    date_vista = list(reversed(date_sel)) if recenti else date_sel
    righe = S.righe_riepilogo(sel, ris, date_vista)
    st.caption(f"{sum(r['tipo'] == 'esame' for r in righe)} esami · {len(date_sel)} prelievi · "
               "in **rosso** i valori fuori dai riferimenti · passa sul nome per vedere i valori di riferimento")
    st.html(_tabella_html(righe, date_vista))
    c1, c2, c3 = st.columns(3)
    titolo = "Riepilogo analisi del sangue"
    righe_stampa = S.righe_riepilogo(sel, ris, date_sel)
    c1.download_button("🖨️ PDF A4 (orizzontale)", X.pdf_riepilogo(righe_stampa, date_sel, "A4", titolo),
                       file_name=f"Riepilogo_analisi_A4_{date.today():%Y%m%d}.pdf", mime="application/pdf",
                       key="sal_pdf4", width="stretch")
    c2.download_button("🖨️ PDF A3 (orizzontale)", X.pdf_riepilogo(righe_stampa, date_sel, "A3", titolo),
                       file_name=f"Riepilogo_analisi_A3_{date.today():%Y%m%d}.pdf", mime="application/pdf",
                       key="sal_pdf3", width="stretch")
    c3.download_button("⬇️ Excel", X.excel_riepilogo(righe_stampa, date_sel),
                       file_name=f"Riepilogo_esami_{date.today():%Y%m%d}.xlsx", key="sal_xls", width="stretch")
    st.caption("PDF ed Excel contengono gli esami e il periodo scelti nei filtri qui sopra.")


# --------------------------------------------------------------------------
# Andamento
# --------------------------------------------------------------------------
def sezione_andamento():
    es, ris = S.esami(), S.risultati()
    if es.empty or ris.empty:
        st.info("Nessuna analisi ancora.")
        return
    etich = {int(r["id"]): f"{r['nome']} ({r['unita']})" if r["unita"] else r["nome"]
             for _, r in S.ordina(es).iterrows()}
    scelti = st.multiselect("Esami da vedere nel tempo", list(etich), format_func=etich.get, max_selections=6,
                            default=[i for i in list(etich) if "COLESTEROLO TOTALE" in etich[i].upper()][:1],
                            key="sal_and")
    for eid in scelti:
        e = es[es["id"] == eid].iloc[0]
        d = ris[(ris["esame_id"] == eid) & ris["valore"].notna()].copy()
        if d.empty:
            st.caption(f"{etich[eid]}: nessun valore numerico.")
            continue
        d["Data"] = pd.to_datetime(d["data"])
        d["fuori"] = d.apply(lambda r: S.fuori_range(r["valore"], e.to_dict(), r["fuori"]), axis=1)
        st.markdown(f"**{etich[eid]}**" + (f" · riferimento {e['rif_testo']}" if isinstance(e["rif_testo"], str)
                                           and e["rif_testo"] else ""))
        base = alt.Chart(d).encode(x=alt.X("Data:T", title=None, axis=alt.Axis(format="%m/%y")))
        strati = []
        if pd.notna(e["rif_min"]) or pd.notna(e["rif_max"]):
            lo = e["rif_min"] if pd.notna(e["rif_min"]) else d["valore"].min()
            hi = e["rif_max"] if pd.notna(e["rif_max"]) else d["valore"].max()
            strati.append(alt.Chart(pd.DataFrame({"lo": [lo], "hi": [hi]})).mark_rect(
                color="#1e6b2e", opacity=.08).encode(y="lo:Q", y2="hi:Q"))
        strati.append(base.mark_line(color="#7B1E3A", strokeWidth=2).encode(
            y=alt.Y("valore:Q", title=e["unita"] or None, scale=alt.Scale(zero=False))))
        strati.append(base.mark_circle(size=60).encode(
            y="valore:Q", color=alt.condition("datum.fuori", alt.value("#b3261e"), alt.value("#7B1E3A")),
            tooltip=[alt.Tooltip("Data:T", format="%d/%m/%Y"), alt.Tooltip("testo:N", title="Valore")]))
        st.altair_chart(alt.layer(*strati).properties(height=220), width="stretch")
    if scelti:
        st.caption("La fascia verde indica i valori di riferimento (dall'ultimo referto letto); i punti rossi sono "
                   "fuori dai riferimenti.")


# --------------------------------------------------------------------------
# Nuovo referto
# --------------------------------------------------------------------------
def sezione_nuovo():
    from . import _ass_ai as lettore
    bozza = st.session_state.get("sal_bozza")
    v = st.session_state.get("sal_v", 0)
    es = S.esami()
    if bozza is None:
        modo = st.segmented_control("Come", ["📄 Da un referto PDF", "✍️ A mano", "📥 Dal riepilogo Excel"],
                                    default="📄 Da un referto PDF", key="sal_modo", label_visibility="collapsed")
        if modo == "📄 Da un referto PDF":
            cfg = lettore.configurato()
            st.caption("Carica il PDF del referto: l'assistente AI legge tutti i valori e li abbina agli esami del tuo "
                       "riepilogo, convertendo le unità se il laboratorio le ha cambiate (es. emoglobina da g/l a "
                       "g/dl). Prima di salvare controlli tutto.")
            if cfg:
                forn = "Claude" if cfg.get("fornitore") == "anthropic" else "Gemini"
                st.caption(f"Il referto viene inviato a {forn} solo per la lettura."
                           + (" Con il piano gratuito di Gemini, Google può usare i contenuti inviati: per i dati "
                              "sanitari valuta Claude a consumo." if forn == "Gemini" else ""))
            f = st.file_uploader("Referto (PDF)", type=["pdf"], key=f"sal_pdf_{v}")
            if st.button("🤖 Leggi il referto", type="primary", disabled=not (f and cfg), key=f"sal_leggi_{v}"):
                with st.status("Leggo il referto… (di solito 1-2 minuti)", expanded=True) as box:
                    try:
                        dati = lettore.leggi_documenti([(f.name, f.getvalue())], S.istruzioni_referto(es),
                                                       "Estrai tutti i risultati di questo referto.", box.write)
                    except lettore.ErroreLettura as e:
                        box.update(label="Lettura non riuscita", state="error")
                        st.error(f"Lettura non riuscita: {e}")
                        return
                    box.update(label="Referto letto", state="complete")
                st.session_state["sal_bozza"] = {"dati": dati, "pdf": (f.name, f.getvalue())}
                st.rerun()
            if not cfg:
                st.caption("Per la lettura automatica serve l'assistente AI (lo stesso delle polizze).")
        elif modo == "✍️ A mano":
            _a_mano(es)
        else:
            _importa_excel()
        return

    dati = bozza["dati"]
    tab = S.abbina(dati.get("risultati", []), es)
    st.success(f"Ho letto **{len(tab)}** risultati. Controlla gli abbinamenti (soprattutto le righe ⚠️) e salva.")
    c1, c2 = st.columns([1, 3])
    try:
        giorno0 = date.fromisoformat(str(dati.get("data_prelievo"))[:10])
    except ValueError:
        giorno0 = date.today()
    giorno = c1.date_input("Data del prelievo", giorno0, format="DD/MM/YYYY", key=f"sal_gg_{v}")
    lab = c2.text_input("Laboratorio", dati.get("laboratorio") or "", key=f"sal_lab_{v}")
    pr = S.prelievi()
    if not pr.empty and giorno.isoformat() in set(pr["data"]):
        st.info(f"C'è già un prelievo del {giorno:%d/%m/%Y} nel riepilogo: i valori letti lo aggiorneranno "
                "e il PDF verrà allegato.")
    opzioni = ["➕ Nuovo esame"] + [f"{r['nome']} | {r['unita']}" for _, r in S.ordina(es).iterrows()]
    ed = st.data_editor(
        tab, hide_index=True, width="stretch", key=f"sal_ed_{v}",
        column_order=["Includi", "Nel referto", "Risultato", "Unità referto", "Esame nel riepilogo", "Fattore",
                      "Controlla"],
        disabled=["Nel referto", "Risultato", "Unità referto", "Controlla"],
        column_config={"Esame nel riepilogo": st.column_config.SelectboxColumn(options=opzioni, width="large"),
                       "Fattore": st.column_config.NumberColumn(
                           format="%.4g", help="Valore nel riepilogo = valore del referto × fattore "
                                               "(es. 0,1 per passare da g/l a g/dl)."),
                       "Nel referto": st.column_config.TextColumn(width="medium")})
    # se cambi l'esame abbinato, il fattore si ricalcola dalle unità
    per_chiave = {f"{r['nome']} | {r['unita']}": r for _, r in es.iterrows()}
    for i, r in ed.iterrows():
        if r["Esame nel riepilogo"] != tab.loc[i, "Esame nel riepilogo"] and r["Esame nel riepilogo"] in per_chiave:
            ed.loc[i, "Fattore"] = S.fattore(r["Unità referto"], per_chiave[r["Esame nel riepilogo"]]["unita"])
    mancano = ed[ed["Includi"] & ed["Fattore"].isna()]
    if not mancano.empty:
        st.warning("Indica il fattore di conversione per: " + ", ".join(mancano["Nel referto"]))
    c1, c2 = st.columns([1, 1])
    if c1.button(f"💾 Salva {int(ed['Includi'].sum())} risultati", type="primary", disabled=not mancano.empty,
                 key=f"sal_salva_{v}"):
        n, nuovi = S.salva_referto(giorno.isoformat(), lab.strip(), ed, es, bozza.get("pdf"))
        st.session_state["sal_flash"] = f"Salvati {n} risultati del {giorno:%d/%m/%Y}" + (
            f" ({nuovi} nuovi esami aggiunti al riepilogo)" if nuovi else "") + "."
        _annulla()
        st.rerun()
    if c2.button("✖️ Annulla", key=f"sal_ann_{v}"):
        _annulla()
        st.rerun()


def _annulla():
    st.session_state.pop("sal_bozza", None)
    st.session_state["sal_v"] = st.session_state.get("sal_v", 0) + 1


def _a_mano(es: pd.DataFrame):
    if es.empty:
        st.info("Prima importa il riepilogo Excel o leggi un referto: servono gli esami del catalogo.")
        return
    v = st.session_state.get("sal_v", 0)
    giorno = st.date_input("Data del prelievo", date.today(), format="DD/MM/YYYY", key=f"sal_man_d_{v}")
    ris = S.risultati()
    gia = ris[ris["data"] == giorno.isoformat()].set_index("esame_id")["testo"].to_dict() if not ris.empty else {}
    df = pd.DataFrame([{"id": int(r["id"]), "Gruppo": r["gruppo"], "Esame": r["nome"], "U.M.": r["unita"],
                        "Valore": gia.get(int(r["id"]), "")} for _, r in S.ordina(es).iterrows()])
    st.caption("Scrivi i valori (anche «< 0,30» o testo). Lascia vuoto ciò che non hai fatto.")
    ed = st.data_editor(df, hide_index=True, width="stretch", disabled=["id", "Gruppo", "Esame", "U.M."],
                        column_order=["Gruppo", "Esame", "U.M.", "Valore"], key=f"sal_man_{v}_{giorno}")
    if st.button("💾 Salva", type="primary", key=f"sal_man_ok_{v}"):
        n = 0
        for i, r in ed.iterrows():
            if str(r["Valore"] or "") != str(df.loc[i, "Valore"] or ""):
                S.salva_risultato_manuale(giorno.isoformat(), int(r["id"]), r["Valore"])
                n += 1
        st.session_state["sal_flash"] = f"Aggiornati {n} valori del {giorno:%d/%m/%Y}."
        _annulla()
        st.rerun()


def _importa_excel():
    st.caption("Carica il tuo riepilogo (righe = esami con unità di misura, colonne = date dei prelievi). "
               "Esami e valori già presenti vengono aggiornati, non duplicati.")
    v = st.session_state.get("sal_v", 0)
    f = st.file_uploader("Riepilogo (.xlsx)", type=["xlsx"], key=f"sal_xlsx_{v}")
    if not f:
        return
    try:
        dati = S.leggi_riepilogo_excel(f.getvalue())
    except Exception as e:
        st.error(f"Non riesco a leggere il file: {e}")
        return
    n_val = sum(len(r["valori"]) for r in dati["righe"])
    st.markdown(f"Trovati **{len(dati['righe'])} esami**, **{len(dati['date'])} prelievi** "
                f"(dal {dati['date'][0]:%d/%m/%Y} al {dati['date'][-1]:%d/%m/%Y}) e **{n_val} valori**.")
    st.dataframe(pd.DataFrame([{"Esame": r["nome"], "U.M.": r["unita"], "Gruppo": S.gruppo_di(r["nome"]),
                                "Valori": len(r["valori"])} for r in dati["righe"]]),
                 hide_index=True, width="stretch", height=280)
    if st.button("📥 Importa", type="primary", key=f"sal_xlsx_ok_{v}"):
        n_es, n_v = S.importa_riepilogo(dati)
        st.session_state["sal_flash"] = f"Importati {n_es} esami e {n_v} valori."
        _annulla()
        st.rerun()


# --------------------------------------------------------------------------
# Prelievi e referti / catalogo esami
# --------------------------------------------------------------------------
def sezione_prelievi():
    pr = S.prelievi()
    if pr.empty:
        st.info("Nessun prelievo ancora.")
        return
    pr = pr.sort_values("data", ascending=False)
    et = {int(r["id"]): f"{_it(r['data'])} · {r['n']} esami" + (f" · {r['laboratorio']}" if r["laboratorio"] else "")
          + (" · 📄" if r["percorso"] else "") for _, r in pr.iterrows()}
    pid = st.selectbox("Prelievo", list(et), format_func=et.get, key="sal_pr_sel")
    p = pr[pr["id"] == pid].iloc[0]
    if p["percorso"]:
        f = db.percorso_assoluto(p["percorso"])
        if f.exists():
            st.download_button(f"📄 {p['nome_file']}", f.read_bytes(), file_name=p["nome_file"],
                               mime="application/pdf", key=f"sal_pr_dl_{pid}")
    es = S.esami().set_index("id")
    r = db.leggi_df("SELECT esame_id, testo, rif_testo FROM sal_risultati WHERE prelievo_id = ?", (pid,))
    if not r.empty:
        r["Esame"] = r["esame_id"].map(es["nome"])
        r["U.M."] = r["esame_id"].map(es["unita"])
        r["ord"] = r["esame_id"].map(es["ordine"])
        r = r.sort_values("ord")
    ver = st.session_state.get("sal_prv", 0)
    st.caption("Puoi correggere un valore scrivendo nella colonna «Valore» (vuoto = elimina).")
    ed = st.data_editor(r[["esame_id", "Esame", "U.M.", "testo", "rif_testo"]].rename(
        columns={"testo": "Valore", "rif_testo": "Riferimento nel referto"}) if not r.empty else pd.DataFrame(),
        hide_index=True, width="stretch", disabled=["esame_id", "Esame", "U.M.", "Riferimento nel referto"],
        column_order=["Esame", "U.M.", "Valore", "Riferimento nel referto"], key=f"sal_pr_ed_{pid}_{ver}")
    c1, c2 = st.columns([1, 1])
    if not r.empty and c1.button("💾 Salva correzioni", key=f"sal_pr_ok_{pid}_{ver}"):
        orig = dict(zip(r["esame_id"], r["testo"]))
        for _, x in ed.iterrows():
            if str(x["Valore"] or "") != str(orig.get(x["esame_id"]) or ""):
                S.salva_risultato_manuale(p["data"], int(x["esame_id"]), x["Valore"])
        st.session_state["sal_prv"] = ver + 1
        st.session_state["sal_flash"] = "Correzioni salvate."
        st.rerun()
    with c2.popover("🗑️ Elimina prelievo"):
        st.write(f"Verranno eliminati il prelievo del {_it(p['data'])}, i suoi valori e il PDF allegato.")
        if st.button("Elimina definitivamente", type="primary", key=f"sal_pr_del_{pid}"):
            if p["percorso"]:
                try:
                    db.percorso_assoluto(p["percorso"]).unlink()
                except OSError:
                    pass
            db.esegui("DELETE FROM sal_risultati WHERE prelievo_id = ?", (pid,))
            db.esegui("DELETE FROM sal_prelievi WHERE id = ?", (pid,))
            st.session_state["sal_flash"] = "Prelievo eliminato."
            st.rerun()


def sezione_esami():
    es = S.ordina(S.esami())
    if es.empty:
        st.info("Nessun esame ancora.")
        return
    st.caption("Nomi, unità, gruppi e valori di riferimento degli esami del riepilogo. I riferimenti si aggiornano "
               "da soli quando leggi un referto; «Ordine» decide la posizione dentro il gruppo.")
    ver = st.session_state.get("sal_esv", 0)
    vista = es[["id", "gruppo", "nome", "unita", "ordine", "rif_min", "rif_max", "rif_testo"]].copy()
    vista.insert(0, "🗑️", False)
    ed = st.data_editor(vista, hide_index=True, width="stretch", disabled=["id"], key=f"sal_es_{ver}",
                        column_order=["🗑️", "gruppo", "nome", "unita", "ordine", "rif_min", "rif_max", "rif_testo"],
                        column_config={"gruppo": st.column_config.SelectboxColumn("Gruppo", options=S.ORDINE_GRUPPI),
                                       "nome": st.column_config.TextColumn("Esame", width="medium"),
                                       "unita": st.column_config.TextColumn("U.M."),
                                       "ordine": st.column_config.NumberColumn("Ordine", format="%.0f"),
                                       "rif_min": st.column_config.NumberColumn("Rif. min"),
                                       "rif_max": st.column_config.NumberColumn("Rif. max"),
                                       "rif_testo": st.column_config.TextColumn("Riferimento", width="medium")})
    togli = ed[ed["🗑️"]]
    if st.button("💾 Salva" + (f" ed elimina {len(togli)} esami con i loro valori" if len(togli) else ""),
                 type="primary", key=f"sal_es_ok_{ver}"):
        with db.connessione() as conn:
            for _, r in ed.iterrows():
                if r["🗑️"]:
                    for t in ("sal_risultati", "sal_alias"):
                        conn.execute(f"DELETE FROM {t} WHERE esame_id = ?", (int(r["id"]),))
                    conn.execute("DELETE FROM sal_esami WHERE id = ?", (int(r["id"]),))
                    continue
                conn.execute("UPDATE sal_esami SET gruppo=?, nome=?, unita=?, ordine=?, rif_min=?, rif_max=?, "
                             "rif_testo=? WHERE id=?",
                             (r["gruppo"], str(r["nome"]).strip(), str(r["unita"] or "").strip(), r["ordine"],
                              None if pd.isna(r["rif_min"]) else float(r["rif_min"]),
                              None if pd.isna(r["rif_max"]) else float(r["rif_max"]),
                              r["rif_testo"] if isinstance(r["rif_testo"], str) and r["rif_testo"].strip() else None,
                              int(r["id"])))
        st.session_state["sal_esv"] = ver + 1
        st.session_state["sal_flash"] = "Esami aggiornati."
        st.rerun()


# --------------------------------------------------------------------------
# Documenti
# --------------------------------------------------------------------------
def _data_da_nome(nome: str) -> date | None:
    m = re.search(r"(20\d\d)[-_.](\d\d)[-_.](\d\d)", nome) or re.search(r"(\d\d)[-_.](\d\d)[-_.](20\d\d)", nome)
    if not m:
        return None
    a, b, c = m.groups()
    try:
        return date(int(a), int(b), int(c)) if len(a) == 4 else date(int(c), int(b), int(a))
    except ValueError:
        return None


def _titolo_da_nome(nome: str) -> str:
    t = re.sub(r"\.[A-Za-z0-9]{2,4}$", "", nome)
    t = re.sub(r"(20\d\d[-_.]\d\d[-_.]\d\d|\d\d[-_.]\d\d[-_.]20\d\d)", "", t)
    return re.sub(r"[_\s-]+", " ", t).strip(" -_") or nome


def _salva_documento(conn, categoria, giorno, titolo, struttura, note, nome, contenuto) -> None:
    cartella = CARTELLA_DOC / re.sub(r"[^\w]+", "_", categoria or "Altro").strip("_")
    cartella.mkdir(parents=True, exist_ok=True)
    base = re.sub(r"[^\w.\- ]", "_", nome).strip() or "documento"
    dest, n = cartella / base, 1
    while dest.exists():
        stem, _, ext = base.rpartition(".")
        dest = cartella / (f"{stem}_{n}.{ext}" if stem else f"{base}_{n}")
        n += 1
    dest.write_bytes(contenuto)
    conn.execute("INSERT INTO sal_documenti (categoria, data, titolo, struttura, note, nome_file, percorso) "
                 "VALUES (?,?,?,?,?,?,?)", (categoria, giorno, titolo, struttura, note, nome,
                                            db.percorso_relativo(dest)))


def sezione_documenti():
    tot, usato, libero = shutil.disk_usage(db.DATA_DIR)
    peso = sum(f.stat().st_size for f in (db.ARCHIVIO_DIR / "salute").rglob("*") if f.is_file()) \
        if (db.ARCHIVIO_DIR / "salute").exists() else 0
    st.caption(f"💾 Documenti della sezione Salute: {peso / 1e6:.1f} MB · spazio libero sul disco dell'app: "
               f"{libero / 1e9:.1f} GB su {tot / 1e9:.1f} GB")

    with st.expander("➕ Aggiungi documenti", expanded=False):
        v = st.session_state.get("sal_docv", 0)
        files = st.file_uploader("Documenti (PDF, immagini, …)", accept_multiple_files=True, key=f"sal_doc_{v}")
        c1, c2, c3 = st.columns([1.6, 1, 1.6])
        cat = c1.selectbox("Categoria", CATEGORIE, key=f"sal_doc_cat_{v}")
        giorno = c2.date_input("Data", None, format="DD/MM/YYYY", key=f"sal_doc_d_{v}",
                               help="Se la lasci vuota, la prendo dal nome del file (es. 2026-07-18 …).")
        strutt = c3.text_input("Struttura / medico", key=f"sal_doc_s_{v}", placeholder="es. Cerba Piacenza")
        note = st.text_input("Note", key=f"sal_doc_n_{v}")
        if files and st.button(f"📎 Archivia {len(files)} document{'o' if len(files) == 1 else 'i'}", type="primary",
                               key=f"sal_doc_ok_{v}"):
            with db.connessione() as conn:
                for f in files:
                    g = giorno or _data_da_nome(f.name)
                    _salva_documento(conn, cat, g.isoformat() if g else None, _titolo_da_nome(f.name),
                                     strutt.strip() or None, note.strip() or None, f.name, f.getvalue())
            st.session_state["sal_docv"] = v + 1
            st.session_state["sal_flash"] = f"Archiviati {len(files)} documenti in «{cat}»."
            st.rerun()

    docs = db.leggi_df("SELECT * FROM sal_documenti ORDER BY data DESC, id DESC")
    if docs.empty:
        st.info("Nessun documento ancora.")
    else:
        c1, c2, c3 = st.columns([2.5, 1, 2])
        presenti = [c for c in CATEGORIE if c in set(docs["categoria"])] + \
            sorted(set(docs["categoria"].dropna()) - set(CATEGORIE))
        cat = c1.pills("Categoria", presenti, selection_mode="multi", key="sal_doc_f")
        anni = sorted({str(d)[:4] for d in docs["data"].dropna()}, reverse=True)
        anno = c2.selectbox("Anno", ["Tutti", *anni], key="sal_doc_a")
        cerca = c3.text_input("Cerca", key="sal_doc_q", placeholder="titolo, struttura, note…")
        vista = docs
        if cat:
            vista = vista[vista["categoria"].isin(cat)]
        if anno != "Tutti":
            vista = vista[vista["data"].fillna("").str.startswith(anno)]
        if cerca.strip():
            q = cerca.strip().lower()
            vista = vista[vista[["titolo", "struttura", "note", "nome_file"]].fillna("").apply(
                lambda r: q in " ".join(r).lower(), axis=1)]
        st.caption(f"{len(vista)} documenti")
        for categoria, g in vista.groupby("categoria", sort=False):
            st.markdown(f"**{categoria}**")
            for _, d in g.iterrows():
                f = db.percorso_assoluto(d["percorso"])
                c1, c2, c3 = st.columns([4, 2.2, .5], vertical_alignment="center")
                etichetta = f"📄 {_it(d['data'])} · {d['titolo']}" if d["data"] else f"📄 {d['titolo']}"
                if f.exists():
                    c1.download_button(etichetta, f.read_bytes(), file_name=d["nome_file"], key=f"sal_dl_{d['id']}")
                else:
                    c1.caption(etichetta + " (file non trovato)")
                c2.caption(" · ".join(x for x in (d["struttura"], d["note"]) if isinstance(x, str) and x))
                if c3.button("🗑️", key=f"sal_del_{d['id']}", help="Elimina questo documento"):
                    try:
                        f.unlink()
                    except OSError:
                        pass
                    db.esegui("DELETE FROM sal_documenti WHERE id = ?", (int(d["id"]),))
                    st.rerun()
        with st.expander("✏️ Modifica categoria, data e titoli"):
            ver = st.session_state.get("sal_docmv", 0)
            base = vista[["id", "categoria", "data", "titolo", "struttura", "note"]].copy()
            base["data"] = pd.to_datetime(base["data"], errors="coerce").dt.date
            ed = st.data_editor(base, hide_index=True, width="stretch", disabled=["id"], key=f"sal_docm_{ver}",
                                column_order=["categoria", "data", "titolo", "struttura", "note"],
                                column_config={"categoria": st.column_config.SelectboxColumn(options=CATEGORIE),
                                               "data": st.column_config.DateColumn(format="DD/MM/YYYY")})
            if st.button("💾 Salva", key=f"sal_docm_ok_{ver}"):
                for _, r in ed.iterrows():
                    db.esegui("UPDATE sal_documenti SET categoria=?, data=?, titolo=?, struttura=?, note=? WHERE id=?",
                              (r["categoria"], r["data"].isoformat() if isinstance(r["data"], date) else None,
                               r["titolo"], r["struttura"], r["note"], int(r["id"])))
                st.session_state["sal_docmv"] = ver + 1
                st.rerun()

    with st.expander("📦 Importa un pacchetto di documenti (.zip)"):
        st.caption("Per importare in una volta molti documenti già ordinati (ad esempio quelli preparati dal tuo "
                   "Google Drive): uno .zip con i file e un indice «indice.json».")
        v = st.session_state.get("sal_zipv", 0)
        z = st.file_uploader("Pacchetto (.zip)", type=["zip"], key=f"sal_zip_{v}")
        if z and st.button("📦 Importa il pacchetto", type="primary", key=f"sal_zip_ok_{v}"):
            try:
                with zipfile.ZipFile(z) as arch:
                    indice = json.loads(arch.read("indice.json").decode("utf-8"))
                    n_doc = 0
                    with db.connessione() as conn:
                        for d in indice.get("documenti", []):
                            try:
                                contenuto = arch.read(d["file"])
                            except KeyError:
                                continue
                            _salva_documento(conn, d.get("categoria") or "Altro", d.get("data"),
                                             d.get("titolo") or _titolo_da_nome(d["file"]), d.get("struttura"),
                                             d.get("note"), d["file"].rsplit("/", 1)[-1], contenuto)
                            n_doc += 1
                    n_p, n_r = S.importa_analisi_pacchetto(indice.get("analisi", []), arch)
            except (KeyError, ValueError, zipfile.BadZipFile) as e:
                st.error(f"Pacchetto non valido: {e}")
                return
            st.session_state["sal_zipv"] = v + 1
            st.session_state["sal_flash"] = (f"Importati {n_doc} documenti" +
                                             (f", {n_p} prelievi con {n_r} valori" if n_p else "") + ".")
            st.rerun()


# --------------------------------------------------------------------------
SEZIONI = ["🩸 Analisi del sangue", "📁 Documenti"]
SOTTO = ["📋 Riepilogo", "📈 Andamento", "➕ Nuovo referto", "🗂️ Prelievi e referti", "⚙️ Esami"]


def render():
    with db.connessione() as conn:
        init_db(conn)
    st.title(f"{MODULE_INFO['icona']} {MODULE_INFO['titolo']}")
    if msg := st.session_state.pop("sal_flash", None):
        st.toast(msg, icon="✅")
    sezione = st.radio("Sezione", SEZIONI, horizontal=True, key="sal_sezione", label_visibility="collapsed")
    st.divider()
    if sezione == "📁 Documenti":
        sezione_documenti()
        return
    sotto = st.segmented_control("Vista", SOTTO, default=SOTTO[0], key="sal_sotto", label_visibility="collapsed")
    {"📋 Riepilogo": sezione_riepilogo, "📈 Andamento": sezione_andamento, "➕ Nuovo referto": sezione_nuovo,
     "🗂️ Prelievi e referti": sezione_prelievi, "⚙️ Esami": sezione_esami}.get(sotto or SOTTO[0])()
