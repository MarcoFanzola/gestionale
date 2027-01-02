"""
app.py - Punto di ingresso del Gestionale personale.

Avvio:  streamlit run app.py

Architettura a plugin: ogni file .py dentro modules/ (che non inizi con "_")
viene scoperto automaticamente e aggiunto al menu laterale, purché definisca:

    MODULE_INFO = {"titolo": "...", "icona": "🔖", "ordine": 50}
    def render(): ...                # disegna la pagina del modulo
    def init_db(conn): ...           # (facoltativo) crea le proprie tabelle

Per aggiungere un modulo basta copiare modules/_modello_modulo.py con un nuovo
nome: non serve modificare questo file.
"""
from __future__ import annotations

import importlib
import os
import pkgutil
import threading
import traceback
from pathlib import Path

import altair as alt
import streamlit as st

import database as db

if not hasattr(db, "DATA_DIR"):
    # Il server era stato avviato con una versione precedente di database.py: la ricarico
    # (succede se si aggiornano i file mentre l'app è aperta).
    importlib.reload(db)

import accesso

# Grafici: numeri all'italiana (1.234,56) in assi ed etichette
_LOCALE_IT = {"number": {"decimal": ",", "thousands": ".", "grouping": [3], "currency": ["€ ", ""]}}
try:
    @alt.theme.register("italiano", enable=True)
    def _tema_italiano():
        return alt.theme.ThemeConfig({"config": {"locale": _LOCALE_IT}})
except AttributeError:  # altair < 5.5
    alt.themes.register("italiano", lambda: {"config": {"locale": _LOCALE_IT}})
    alt.themes.enable("italiano")
import archivio_dati
import inbox

_ASSETS = Path(__file__).resolve().parent / "assets"
_ICONA = _ASSETS / "icona.png"

st.set_page_config(
    page_title="Gestionale personale",
    page_icon=str(_ICONA) if _ICONA.exists() else "🗂️",
    layout="wide",
    initial_sidebar_state="collapsed",   # nessun menu laterale: si naviga dalla pagina iniziale
)

PAGINA_INBOX = "__inbox__"
PAGINA_HOME = "__home__"
ORDINE_INBOX = 50   # nel menu e nella pagina iniziale: prima della Cantina Vini

# App installata sul PC (finestra propria): si apre sempre a tutto schermo. Windows a volte ignora
# «Esegui: ingrandita» per le app web installate, quindi la finestra si allarga da sola una volta per sessione.
if not st.session_state.get("_finestra_grande"):
    st.session_state["_finestra_grande"] = True
    import streamlit.components.v1 as _componenti
    _componenti.html("""<script>
      try {
        const w = window.top;
        const app = w.matchMedia('(display-mode: standalone)').matches ||
                    w.matchMedia('(display-mode: window-controls-overlay)').matches;
        const mobile = /Android|iPhone|iPad/i.test(w.navigator.userAgent);
        if (app && !mobile && w.outerWidth < w.screen.availWidth - 40) {
          w.moveTo(w.screen.availLeft || 0, w.screen.availTop || 0);
          w.resizeTo(w.screen.availWidth, w.screen.availHeight);
        }
      } catch (e) {}
    </script>""", height=0)

# Versione online: accesso con Google riservato alle email autorizzate (sul PC non fa nulla)
accesso.richiedi_accesso(_ICONA)

# Sul PC, dopo il trasferimento online: questa è solo una copia d'archivio
_FILE_ONLINE = db.BASE_DIR / "versione_online.txt"
if not db.IN_CLOUD and _FILE_ONLINE.exists():
    _url = (_FILE_ONLINE.read_text(encoding="utf-8").strip().splitlines() or [""])[0].strip()
    st.error(f"### ⚠️ Questa è la vecchia copia d'archivio sul PC\n"
             f"I dati aggiornati sono nella **versione online**: [{_url}]({_url}). "
             "Le modifiche fatte qui **non** arrivano online.")


# --------------------------------------------------------------------------
# Scoperta automatica dei moduli
# --------------------------------------------------------------------------
def scopri_moduli():
    import modules

    trovati, errori = [], []
    for info in pkgutil.iter_modules(modules.__path__):
        if info.name.startswith("_"):
            continue  # file di modello / privati
        try:
            mod = importlib.import_module(f"modules.{info.name}")
        except Exception:
            errori.append((info.name, traceback.format_exc()))
            continue
        meta = getattr(mod, "MODULE_INFO", None)
        if not isinstance(meta, dict) or not callable(getattr(mod, "render", None)):
            errori.append((info.name, "Manca MODULE_INFO (dict) o la funzione render()."))
            continue
        meta = {"id": info.name, "titolo": info.name, "icona": "📦", "ordine": 100, **meta}
        trovati.append((meta, mod))  # i moduli "nascosti" vengono inizializzati ma non vanno nel menu
    trovati.sort(key=lambda x: (x[0]["ordine"], x[0]["titolo"]))
    return trovati, errori


@st.cache_resource(show_spinner="Preparazione database…")
def inizializza(ids_moduli: tuple, _moduli: list):
    """Eseguita una volta per server (e di nuovo se cambia l'elenco dei moduli)."""
    db.init_core()
    errori = []
    for meta, mod in _moduli:
        funzione = getattr(mod, "init_db", None)
        if callable(funzione):
            try:
                db.init_modulo(funzione)
            except Exception:
                errori.append((meta["id"], traceback.format_exc()))
    if not db.IN_CLOUD:
        try:
            import collegamenti
            collegamenti.assicura_in_background()   # menu Start e desktop (solo sul PC)
        except Exception:
            errori.append(("collegamenti", traceback.format_exc()))
    try:
        db.backup_giornaliero()
    except Exception:
        errori.append(("backup", traceback.format_exc()))
    return errori


moduli, errori_import = scopri_moduli()
errori_init = inizializza(tuple(m["id"] for m, _ in moduli), moduli)
per_id = {m["id"]: (m, mod) for m, mod in moduli}

# Pagina di scambio dati con le attività automatiche (indirizzo: .../?scambio=1)
if st.query_params.get("scambio"):
    import scambio
    scambio.render()
    st.stop()

# --------------------------------------------------------------------------
# Impostazioni di pagina
# --------------------------------------------------------------------------
# Pagina in italiano e "da non tradurre": niente proposta di traduzione del browser
st.html("""<script>
  const d = document;
  d.documentElement.lang = "it";
  // Numeri nelle tabelle: punto per le migliaia anche sotto 10.000 (1.234,56). Il formato italiano del
  // browser non separa le migliaia dei numeri di 4 cifre, quello tedesco sì ed è identico per il resto.
  try {
    if (!window.__numeriItaliani) {
      Object.defineProperty(Navigator.prototype, "languages", {get: () => ["de-DE", "it-IT"], configurable: true});
      window.__numeriItaliani = true;
    }
  } catch (e) {}
  d.documentElement.setAttribute("translate", "no");
  if (!d.querySelector('meta[name="google"]')) {
    const m = d.createElement("meta"); m.name = "google"; m.content = "notranslate"; d.head.appendChild(m);
  }
  // App installabile sul telefono (Android: menu di Chrome > "Installa app")
  const aggiungi = (tag, attr) => {
    const sel = tag + Object.entries(attr).filter(([k]) => k !== "href" && k !== "content")
                                     .map(([k, v]) => `[${k}="${v}"]`).join("");
    if (d.head.querySelector(sel)) return;
    const e = d.createElement(tag); Object.entries(attr).forEach(([k, v]) => e.setAttribute(k, v)); d.head.appendChild(e);
  };
  aggiungi("link", {rel: "manifest", href: "/app/static/manifest.json"});
  aggiungi("link", {rel: "apple-touch-icon", href: "/app/static/apple-touch-icon.png"});
  aggiungi("meta", {name: "theme-color", content: "#1b2440"});
  aggiungi("meta", {name: "mobile-web-app-capable", content: "yes"});
  aggiungi("meta", {name: "apple-mobile-web-app-title", content: "Gestionale"});
</script>""", unsafe_allow_javascript=True)

# Impaginazione più compatta ed elegante: meno spazio in alto, titoli più sobri
st.html("""<style>
  /* barra in alto fissa: logo + titolo (in Home) o tasto Home (nelle sezioni); il contenuto scorre sotto */
  header[data-testid="stHeader"] { height: 3.75rem; background: #ffffff; box-shadow: 0 1px 0 rgba(27,36,64,.08); }
  .stMainBlockContainer, .block-container { padding-top: 4.6rem !important; padding-bottom: 2rem !important; }
  .barra-fissa, .st-key-torna_home { position: fixed !important; top: 0; left: 4.2rem; height: 3.75rem;
       z-index: 999995; display: flex; align-items: center; width: auto !important; }
  .barra-fissa { font-size: 1.45rem; font-weight: 650; color: #1b2440; letter-spacing: -0.01em;
       white-space: nowrap; pointer-events: none; }
  .st-key-torna_home button { min-height: 0; height: 2.35rem; padding: 0 .85rem; }
  @media (max-width: 640px) { .barra-fissa { font-size: 1.2rem; } }
  h1 { font-size: 1.85rem !important; font-weight: 600 !important; letter-spacing: -0.01em;
       padding: 0 0 .35rem 0 !important; margin: 0 !important; line-height: 1.2 !important; }
  h1 + div, h1 ~ div { margin-top: 0; }
  [data-testid="stHeadingWithActionElements"] { border-bottom: 1px solid rgba(123,30,58,.18); margin-bottom: .5rem; }
  [data-testid="stMetricValue"] { font-size: 1.85rem !important; font-weight: 500; }
  [data-testid="stMetricLabel"] p { font-size: .86rem; color: #6b6b6b; }
  hr { margin: .6rem 0 1rem 0 !important; }
  /* Tabelle: barre di scorrimento sempre visibili (orizzontale e verticale) */
  [data-testid="stDataFrame"] .dvn-scroller, [data-testid="stDataFrameResizable"] .dvn-scroller {
    scrollbar-width: auto !important; scrollbar-color: #9aa0a6 #eef0f2 !important; }
  [data-testid="stDataFrame"] .dvn-scroller::-webkit-scrollbar { height: 12px; width: 12px; display: block; }
  [data-testid="stDataFrame"] .dvn-scroller::-webkit-scrollbar-thumb { background: #9aa0a6; border-radius: 6px; }
  [data-testid="stDataFrame"] .dvn-scroller::-webkit-scrollbar-track { background: #eef0f2; }
  [data-testid="stSidebarHeader"] { padding-bottom: .25rem; }
  [data-testid="stSidebarUserContent"] { padding-top: .5rem; }
  [data-testid="stSidebarUserContent"] h2 { font-size: 1.25rem !important; font-weight: 600 !important; }
</style>""")

if _ICONA.exists():
    st.logo(str(_ICONA), size="large")
# Navigazione: niente menu laterale, si passa sempre dalla pagina iniziale (riquadri) e dal tasto Home
n_inbox = inbox.conta_file()
voci_menu = sorted([(m["ordine"], m["id"]) for m, _ in moduli if not m.get("nascosto")]
                   + [(ORDINE_INBOX, PAGINA_INBOX)])
opzioni = [PAGINA_HOME] + [pid for _, pid in voci_menu]
if st.session_state.get("pagina") not in opzioni:
    st.session_state["pagina"] = PAGINA_HOME
pagina = st.session_state["pagina"]

st.html("""<style>
  [data-testid="stSidebar"], [data-testid="stSidebarCollapsedControl"], [data-testid="stExpandSidebarButton"],
  [data-testid="stSidebarCollapseButton"] { display: none !important; }
  .st-key-torna_home button { font-size: 1.15rem !important; font-weight: 600; padding: .55rem 1.4rem !important;
    border-radius: .9rem !important; border: 1px solid rgba(123,30,58,.35) !important; color: #7B1E3A !important;
    background: #fbf7f8 !important; min-height: 2.9rem; }
  .st-key-torna_home button:hover { background: #f3e9ec !important; border-color: #7B1E3A !important; }
  .st-key-torna_home button p { font-size: 1.15rem !important; }
  .st-key-torna_home [data-testid="stIconMaterial"] { font-size: 1.5rem !important; }
</style>""")


def _pannello_sistema() -> None:
    """In fondo alla pagina iniziale: avvisi e strumenti di sistema (prima stavano nel menu laterale)."""
    if n_inbox:
        st.info(f"📲 {n_inbox} file in arrivo dallo smartphone da smistare.")
    for nome, err in errori_import + errori_init:
        with st.expander(f"⚠️ Problema nel modulo '{nome}'"):
            st.code(err)
    with st.expander("ℹ️ Sistema"):
        accesso.pannello_utente()
        st.caption(("Versione online" if db.IN_CLOUD else f"Versione sul PC · cartella `{db.BASE_DIR.name}`")
                   + " · Database: `gestionale.db` · Backup automatici giornalieri")
        if st.button("💾 Crea backup ora"):
            from datetime import datetime
            dest = db.backup(f"gestionale_manuale_{datetime.now():%Y%m%d_%H%M%S}.db")
            st.success(f"Backup creato: {dest.name}" if dest else "Database non ancora presente.")
        if st.button("📦 Prepara il file con tutti i dati",
                     help="Database, etichette, fasi di vita, valori di mercato e documenti in un unico .zip: "
                          "serve come backup completo o per trasferire i dati tra PC e versione online."):
            st.session_state["_pacchetto_dati"] = (archivio_dati.esporta(), archivio_dati.nome_file())
        if st.session_state.get("_pacchetto_dati"):
            dati_zip, nome_zip = st.session_state["_pacchetto_dati"]
            st.download_button(f"⬇️ Scarica {nome_zip} ({len(dati_zip) / 1e6:.1f} MB)", dati_zip, nome_zip,
                               mime="application/zip", type="primary")
        with st.popover("⬆️ Ripristina da un file di dati"):
            st.caption("Sostituisce TUTTI i dati attuali con quelli del file (prima viene fatto un backup "
                       "di sicurezza del database).")
            caricato = st.file_uploader("File .zip esportato dal Gestionale", type=["zip"], key="ripristino_zip")
            if caricato is not None:
                try:
                    riep = archivio_dati.controlla(caricato.getvalue())
                    st.info(f"File valido: {riep['bottiglie']} bottiglie disponibili, {riep['etichette']} etichette, "
                            f"{riep['file']} file in tutto.")
                    if st.checkbox("Confermo: sostituisci i dati attuali", key="ripristino_ok") and \
                            st.button("Ripristina ora", type="primary", key="ripristino_vai"):
                        archivio_dati.ripristina(caricato.getvalue())
                        st.cache_resource.clear()
                        st.cache_data.clear()
                        st.success("Dati ripristinati. Ricarico l'app…")
                        st.rerun()
                except ValueError as e:
                    st.error(str(e))
        if not db.IN_CLOUD and st.button("⏻ Chiudi l'app",
                                         help="Spegne il Gestionale. Per riaprirlo usa il collegamento nel menu Start."):
            st.success("Gestionale chiuso: puoi chiudere questa finestra.")
            threading.Timer(1.5, os._exit, args=(0,)).start()



# --------------------------------------------------------------------------
# Pagina iniziale: le sezioni come riquadri (tile)
# --------------------------------------------------------------------------
def _vai(pid: str) -> None:
    st.session_state["pagina"] = pid


def pagina_iniziale() -> None:
    st.html("""<style>
      .home-titolo { font-size: 1.7rem; font-weight: 600; margin: .2rem 0 .1rem 0; color: #1b2440; }
      .home-sotto { color: #6b6b6b; margin-bottom: 1.2rem; }
      div[class*="st-key-tile_"] button {
        width: 11.5rem; height: 11.5rem; border-radius: 1.4rem; padding: 1rem .8rem;
        background: linear-gradient(160deg, #ffffff 0%, #f6f1f3 100%);
        border: 1px solid rgba(123,30,58,.16); box-shadow: 0 2px 6px rgba(27,36,64,.07);
        transition: transform .12s ease, box-shadow .12s ease, border-color .12s ease; }
      div[class*="st-key-tile_"] button:hover { transform: translateY(-2px); border-color: rgba(123,30,58,.45);
        box-shadow: 0 8px 18px rgba(27,36,64,.12); color: inherit; }
      div[class*="st-key-tile_"] button > div { width: 100%; }
      div[class*="st-key-tile_"] button span[data-has-shortcut] { display: flex; flex-direction: column;
        align-items: center; justify-content: center; gap: .75rem; width: 100%; white-space: normal; }
      div[class*="st-key-tile_"] button .stMarkdownEllipsis, div[class*="st-key-tile_"] button p {
        white-space: normal !important; overflow: visible !important; text-overflow: clip !important;
        display: block !important; -webkit-line-clamp: unset !important; }
      div[class*="st-key-tile_"] button span[data-has-shortcut] > span:first-child {
        height: auto !important; width: auto !important; margin: 0 !important; display: flex !important;
        line-height: 1.1 !important; overflow: visible !important; }
      .st-key-tiles { flex-direction: row !important; flex-wrap: wrap !important; }
      div[class*="st-key-tile_"] button p { font-size: 1.02rem; font-weight: 600; line-height: 1.25;
        text-align: center; color: #1b2440; }
      div[class*="st-key-tile_"] button [data-testid="stIconEmoji"],
      div[class*="st-key-tile_"] button span[role="img"] { font-size: 3.1rem !important; line-height: 1; }
      @media (max-width: 640px) {
        .st-key-tiles { gap: .8rem !important; }
        div[class*="st-key-tile_"] { width: auto !important; flex: 0 0 auto !important; }
        div[class*="st-key-tile_"] button { width: calc(50vw - 1.9rem); height: calc(50vw - 1.9rem);
          min-width: 8.5rem; min-height: 8.5rem; border-radius: 1.2rem; padding: .7rem .5rem; }
        div[class*="st-key-tile_"] button p { font-size: .92rem; }
        div[class*="st-key-tile_"] button [data-testid="stIconEmoji"],
        div[class*="st-key-tile_"] button span[role="img"] { font-size: 2.5rem !important; }
        .home-titolo { font-size: 1.4rem; }
      }
    </style>""")
    st.html('<div class="barra-fissa">Gestionale personale</div>')
    with st.container(horizontal=True, gap="medium", key="tiles"):
        for pid in opzioni[1:]:
            if pid == PAGINA_INBOX:
                icona, titolo = "📥", "Inbox da mobile" + (f" ({n_inbox})" if n_inbox else "")
            else:
                m = per_id[pid][0]
                icona, titolo = m["icona"], m["titolo"]
            st.button(titolo, icon=icona, key=f"tile_{pid}", on_click=_vai, args=(pid,))
    st.divider()
    _pannello_sistema()


# --------------------------------------------------------------------------
# Pagina selezionata
# --------------------------------------------------------------------------
if pagina != PAGINA_HOME:
    st.button("Home", icon=":material/home:", key="torna_home", on_click=_vai,
              args=(PAGINA_HOME,), help="Torna alla pagina iniziale con tutte le sezioni")
if pagina == PAGINA_HOME:
    pagina_iniziale()
elif pagina == PAGINA_INBOX:
    inbox.render(moduli)
else:
    meta, mod = per_id[pagina]
    try:
        mod.render()
    except Exception:
        st.error(f"Errore nel modulo **{meta['titolo']}**")
        st.code(traceback.format_exc())
