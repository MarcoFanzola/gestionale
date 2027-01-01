"""
Modulo - Assistente AI
======================
Chat in cui interrogare l'app: abbinamenti cibo-vino, menù, cosa aprire, ecc.

- Ogni modulo può offrire una funzione contesto_ai() -> str con i propri dati;
  l'assistente le raccoglie tutte e le passa al modello AI insieme alla domanda.
- Servizi supportati (chiamati via HTTPS, senza librerie aggiuntive):
    * Google Gemini  - con piano gratuito (chiave da Google AI Studio)
    * Anthropic Claude - a pagamento a consumo (chiave dalla Claude Console)
- La chiave viene salvata solo su questo PC, nella cartella utente
  (~/.gestionale/assistente.json), fuori da OneDrive.
"""
from __future__ import annotations

import importlib
import json
import pkgutil
import re
import time
import urllib.error
import urllib.request
from pathlib import Path

import streamlit as st

# "nascosto": non compare nel menu laterale; la chat è una sottosezione di Cantina Vini.
MODULE_INFO = {"titolo": "Assistente AI", "icona": "💬", "ordine": 80, "nascosto": True}

import database as _db

# Sul PC: nella cartella utente, fuori da OneDrive. Online: sul disco privato dei dati.
FILE_CONFIG = (_db.DATA_DIR / ".impostazioni" / "assistente.json" if _db.IN_CLOUD
               else Path.home() / ".gestionale" / "assistente.json")
TIMEOUT = 90            # attesa massima per una singola risposta
TEMPO_MAX = 150         # attesa massima complessiva di una domanda (tentativi compresi)
_scadenza = {"fine": 0.0}

FORNITORI = {
    "gemini": {"nome": "Google Gemini (piano gratuito)", "link": "https://aistudio.google.com/apikey",
               "modello": "gemini-3.6-flash"},
    "anthropic": {"nome": "Anthropic Claude (a pagamento, pochi centesimi a domanda)",
                  "link": "https://platform.claude.com/settings/keys", "modello": "claude-sonnet-5-5"},
}
MODELLI_CLAUDE = {"claude-sonnet-5-5": "Claude Sonnet 5.5 (consigliato)",
                  "claude-haiku-5-5": "Claude Haiku 5.5 (più economico)",
                  "claude-opus-5-5": "Claude Opus 5.5 (il più accurato, più costoso)"}

SUGGERIMENTI = [
    "Stasera risotto ai funghi porcini: quale vino apro?",
    "Quali vini dovrei bere entro un anno?",
    "Menù di Natale: antipasto di pesce, tortellini in brodo, cappone e panettone. Abbina i miei vini.",
    "Cosa apro per una bistecca alla fiorentina con amici?",
    "Ho un'occasione importante: quali sono le 3 bottiglie migliori da aprire ora?",
    "Quali vini posso tenere ancora a lungo in cantina?",
]

ISTRUZIONI = """Sei il sommelier personale e l'assistente di Marco, integrato nel suo gestionale personale.
Rispondi sempre in italiano, in modo chiaro e cordiale, senza giri di parole.

Hai qui sotto i dati aggiornati dell'app (cantina vini e, se presenti, altre sezioni).
Regole:
- Quando Marco chiede cosa aprire o cosa abbinare, scegli PRIMA tra i vini che ha davvero in cantina,
  citandoli con produttore, nome e annata e indicando dove si trovano (ripiano e posto).
- Tieni conto della fase di vita: preferisci vini in Apice o Maturità; avvisa se un vino è in Gioventù
  (meglio aspettare o decantare a lungo) o in Declino (da bere presto). Indica temperatura e aerazione se note.
- Spiega in breve perché l'abbinamento funziona (struttura, acidità, tannini, sapidità, dolcezza…).
- Se nessun vino della cantina è adatto, dillo chiaramente e suggerisci che tipo di vino comprare.
- Per un menù, proponi un vino per ogni portata (o uno solo che regga tutto il pasto, se richiesto).
- Non inventare bottiglie che non compaiono nei dati. Se un dato manca, dillo.
- Usa elenchi puntati brevi quando aiutano; niente tabelle lunghe.
"""


# --------------------------------------------------------------------------
# Configurazione (fuori da OneDrive)
# --------------------------------------------------------------------------
def leggi_config() -> dict:
    try:
        return json.loads(FILE_CONFIG.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def salva_config(cfg: dict) -> None:
    FILE_CONFIG.parent.mkdir(parents=True, exist_ok=True)
    FILE_CONFIG.write_text(json.dumps(cfg, indent=2), encoding="utf-8")


# --------------------------------------------------------------------------
# Contesto dai moduli
# --------------------------------------------------------------------------
def contesto_app() -> str:
    import modules

    parti = []
    for info in pkgutil.iter_modules(modules.__path__):
        if info.name.startswith("_") or info.name == __name__.rsplit(".", 1)[-1]:
            continue
        try:
            mod = importlib.import_module(f"modules.{info.name}")
            funzione = getattr(mod, "contesto_ai", None)
            if callable(funzione):
                parti.append(funzione())
        except Exception as e:  # un modulo con problemi non blocca l'assistente
            parti.append(f"(dati del modulo {info.name} non disponibili: {e})")
    return "\n\n".join(parti) or "Nessun dato disponibile."


# --------------------------------------------------------------------------
# Chiamate HTTP ai servizi AI
# --------------------------------------------------------------------------
SOVRACCARICO = ("500", "502", "503", "504", "529", "TMO")


class ErroreAI(Exception):
    pass


def _restante() -> float:
    return _scadenza["fine"] - time.monotonic() if _scadenza["fine"] else TIMEOUT


def _post(url: str, corpo: dict, intestazioni: dict) -> dict:
    attesa = min(TIMEOUT, _restante())
    if attesa < 10:
        raise ErroreAI("TMO: tempo esaurito")
    req = urllib.request.Request(url, data=json.dumps(corpo).encode("utf-8"), method="POST",
                                 headers={"Content-Type": "application/json", **intestazioni})
    try:
        with urllib.request.urlopen(req, timeout=attesa) as r:
            return json.loads(r.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        try:
            dettaglio = json.loads(e.read().decode("utf-8"))
            msg = (dettaglio.get("error") or {}).get("message") or str(dettaglio)
        except Exception:
            msg = e.reason
        raise ErroreAI(f"{e.code}: {msg}") from e
    except urllib.error.URLError as e:
        if isinstance(e.reason, TimeoutError):
            raise ErroreAI("TMO: nessuna risposta in tempo") from e
        raise ErroreAI(f"Connessione non riuscita: {e.reason}") from e
    except (TimeoutError, OSError, ValueError) as e:   # risposta lenta, connessione interrotta o illeggibile
        raise ErroreAI("TMO: nessuna risposta in tempo") from e


def modelli_gemini(chiave: str) -> list[str]:
    """Modelli Gemini 'Flash' stabili disponibili per la chiave, dal più recente."""
    req = urllib.request.Request("https://generativelanguage.googleapis.com/v1beta/models?pageSize=200",
                                 headers={"x-goog-api-key": chiave})
    try:
        with urllib.request.urlopen(req, timeout=20) as r:
            dati = json.loads(r.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        raise ErroreAI(f"Chiave Gemini non valida o servizio non raggiungibile ({e.code}).") from e
    except urllib.error.URLError as e:
        raise ErroreAI(f"Connessione non riuscita: {e.reason}") from e
    nomi = []
    for m in dati.get("models", []):
        nome = m.get("name", "").removeprefix("models/")
        if "generateContent" in m.get("supportedGenerationMethods", []) and \
                re.fullmatch(r"gemini-\d+(\.\d+)?-flash(-lite)?", nome):
            nomi.append(nome)

    def ordine(n):
        v = float(re.search(r"gemini-(\d+(?:\.\d+)?)", n).group(1))
        return (-v, "lite" in n)
    return sorted(set(nomi), key=ordine)


def _chiedi_gemini(cfg: dict, sistema: str, storia: list[dict]) -> tuple[str, str]:
    modelli = [cfg.get("modello")] if cfg.get("modello") else []
    modelli += [m for m in cfg.get("modelli_gemini", []) if m not in modelli]
    if not modelli:
        modelli = [FORNITORI["gemini"]["modello"]]
    corpo = {"system_instruction": {"parts": [{"text": sistema}]},
             "contents": [{"role": "user" if m["ruolo"] == "user" else "model", "parts": [{"text": m["testo"]}]}
                          for m in storia],
             "generationConfig": {"temperature": 0.6, "maxOutputTokens": 8192}}
    ultimo = None
    for modello in modelli[:4]:
        for tentativo in range(3):
            if _restante() < 15:
                break
            try:
                ris = _post(f"https://generativelanguage.googleapis.com/v1beta/models/{modello}:generateContent",
                            corpo, {"x-goog-api-key": cfg["chiave"]})
            except ErroreAI as e:
                ultimo = e
                codice = str(e)[:3]
                if codice in SOVRACCARICO and codice != "TMO" and tentativo < 2 and _restante() > 45:
                    time.sleep(5 * (tentativo + 1))   # modello sovraccarico: riprova tra poco
                    continue
                if codice in ("429", "404", "400", "403", *SOVRACCARICO):
                    break  # quota esaurita, modello non disponibile o occupato: prova il successivo
                raise
            cand = (ris.get("candidates") or [{}])[0]
            testo = "".join(p.get("text", "") for p in (cand.get("content") or {}).get("parts", [])
                            if not p.get("thought"))
            if testo.strip():
                return testo, modello
            ultimo = ErroreAI(f"Risposta vuota ({cand.get('finishReason', 'motivo sconosciuto')}).")
            break
    if ultimo and str(ultimo)[:3] in SOVRACCARICO:
        raise ErroreAI("Gemini è sovraccarico o troppo lento in questo momento (succede nel piano "
                       "gratuito): riprova tra qualche minuto.")
    raise ultimo or ErroreAI("Nessun modello Gemini disponibile.")


def _con_riprova(funzione, *args):
    """Ripete la chiamata se il servizio è momentaneamente sovraccarico."""
    for tentativo in range(3):
        try:
            return funzione(*args)
        except ErroreAI as e:
            if str(e)[:3] not in SOVRACCARICO:
                raise
            if tentativo == 2 or _restante() < 40:
                raise ErroreAI("Il servizio AI è sovraccarico o lento in questo momento: "
                               "riprova tra qualche minuto.") from e
            time.sleep(5 * (tentativo + 1))


def _chiedi_claude(cfg: dict, sistema: str, storia: list[dict]) -> tuple[str, str]:
    modello = cfg.get("modello") or FORNITORI["anthropic"]["modello"]
    ris = _con_riprova(_post, "https://api.anthropic.com/v1/messages",
                {"model": modello, "max_tokens": 2500, "system": sistema,
                 "messages": [{"role": "user" if m["ruolo"] == "user" else "assistant", "content": m["testo"]}
                              for m in storia]},
                {"x-api-key": cfg["chiave"], "anthropic-version": "2023-06-01"})
    testo = "".join(b.get("text", "") for b in ris.get("content", []) if b.get("type") == "text")
    if not testo.strip():
        raise ErroreAI("Risposta vuota.")
    return testo, modello


def _con_scadenza(funzione, *args):
    """Esegue una richiesta all'AI con un tempo massimo complessivo."""
    _scadenza["fine"] = time.monotonic() + TEMPO_MAX
    try:
        return funzione(*args)
    finally:
        _scadenza["fine"] = 0.0


def chiedi(cfg: dict, storia: list[dict]) -> tuple[str, str]:
    sistema = ISTRUZIONI + "\n\n=== DATI DELL'APP ===\n" + contesto_app()
    funzione = _chiedi_claude if cfg.get("fornitore") == "anthropic" else _chiedi_gemini
    return _con_scadenza(funzione, cfg, sistema, storia)


# --------------------------------------------------------------------------
# Interfaccia
# --------------------------------------------------------------------------
def _impostazioni(cfg: dict, aperto: bool) -> None:
    with st.expander("⚙️ Impostazioni dell'assistente", expanded=aperto):
        chiavi = list(FORNITORI)
        forn = st.radio("Servizio AI", chiavi, format_func=lambda k: FORNITORI[k]["nome"], horizontal=True,
                        index=chiavi.index(cfg.get("fornitore", "gemini")), key="ai_forn")
        f = FORNITORI[forn]
        if forn == "gemini":
            st.markdown(f"1. Apri **[Google AI Studio]({f['link']})** e accedi con il tuo account Google.  \n"
                        "2. Premi **Create API key** (o *Crea chiave API*) e copiala.  \n"
                        "3. Incollala qui sotto e premi **Salva e prova**.")
            st.caption("Piano gratuito: nessuna carta di credito, con un limite di richieste al giorno. "
                       "Nel piano gratuito Google può usare domande e risposte per migliorare i suoi prodotti.")
        else:
            st.markdown(f"1. Apri la **[Claude Console]({f['link']})** e accedi (account separato "
                        "dall'abbonamento a Claude).  \n2. Ricarica un piccolo credito (es. 5 $) in *Billing*.  \n"
                        "3. Premi **Create key**, copia la chiave (inizia con `sk-ant-`), incollala qui sotto.")
            st.caption("Costo indicativo con Sonnet: circa 1-3 centesimi di dollaro a domanda.")
        stessa = cfg.get("fornitore") == forn
        chiave = st.text_input("Chiave API", value=cfg.get("chiave", "") if stessa else "", type="password",
                               key=f"ai_key_{forn}")
        modello = None
        if forn == "anthropic":
            att = cfg.get("modello") if stessa and cfg.get("modello") in MODELLI_CLAUDE else f["modello"]
            modello = st.selectbox("Modello", list(MODELLI_CLAUDE), format_func=MODELLI_CLAUDE.get,
                                   index=list(MODELLI_CLAUDE).index(att), key="ai_mod_c")
        elif stessa and cfg.get("modelli_gemini"):
            opz = ["(automatico: il più recente)"] + cfg["modelli_gemini"]
            att = cfg.get("modello") or opz[0]
            scelta = st.selectbox("Modello", opz, index=opz.index(att) if att in opz else 0, key="ai_mod_g")
            modello = None if scelta == opz[0] else scelta
        if st.button("💾 Salva e prova", type="primary", disabled=not chiave.strip(), key="ai_salva"):
            nuova = {"fornitore": forn, "chiave": chiave.strip(), "modello": modello}
            try:
                with st.spinner("Verifico la chiave…"):
                    if forn == "gemini":
                        nuova["modelli_gemini"] = modelli_gemini(nuova["chiave"])
                    testo, usato = chiedi(nuova, [{"ruolo": "user", "testo": "Rispondi solo: OK"}])
                salva_config(nuova)
                st.success(f"Funziona! Modello in uso: {usato}. La chiave è salvata solo su questo PC.")
                st.rerun()
            except ErroreAI as e:
                st.error(f"Non funziona: {e}")
        if cfg.get("chiave") and st.button("🗑️ Cancella la chiave salvata", key="ai_canc"):
            salva_config({})
            st.rerun()


def render(titolo: bool = True):
    if titolo:
        st.title("💬 Assistente AI")
    cfg = leggi_config()
    pronto = bool(cfg.get("chiave"))
    _impostazioni(cfg, aperto=not pronto)
    if not pronto:
        st.info("Per usare l'assistente serve una chiave di un servizio AI: scegli il servizio e inserisci "
                "la chiave qui sopra (Google Gemini ha un piano gratuito).")
        return

    storia: list[dict] = st.session_state.setdefault("ai_storia", [])
    c1, c2 = st.columns([5, 1])
    c1.caption("Chiedi abbinamenti, menù, cosa aprire o cosa conservare. L'assistente conosce i vini in cantina, "
               "dove sono, le fasi di vita e i consumi recenti. Le domande e questi dati vengono inviati al "
               f"servizio scelto ({FORNITORI[cfg['fornitore']]['nome'].split(' (')[0]}).")
    if storia and c2.button("🧹 Nuova chat", width="stretch"):
        st.session_state["ai_storia"] = []
        st.rerun()

    domanda = None
    if not storia:
        scelta = st.pills("Prova a chiedere", SUGGERIMENTI, key="ai_sugg")
        if scelta:
            domanda = scelta
    for m in storia:
        with st.chat_message("user" if m["ruolo"] == "user" else "assistant",
                             avatar="🧑" if m["ruolo"] == "user" else "🍷"):
            st.markdown(m["testo"])
            if m.get("modello"):
                st.caption(m["modello"])
    scritta = st.chat_input("Scrivi la tua domanda… (es. cosa abbino a un brasato al Barolo?)")
    domanda = scritta or domanda
    if domanda:
        storia.append({"ruolo": "user", "testo": domanda})
        with st.chat_message("user", avatar="🧑"):
            st.markdown(domanda)
        with st.chat_message("assistant", avatar="🍷"):
            try:
                with st.spinner("Ci penso…"):
                    testo, modello = chiedi(cfg, storia[-20:])
                st.markdown(testo)
                st.caption(modello)
                storia.append({"ruolo": "assistant", "testo": testo, "modello": modello})
            except ErroreAI as e:
                storia.pop()
                st.error(f"L'assistente non ha risposto: {e}")
        st.session_state.pop("ai_sugg", None)
        if len(storia) and storia[-1]["ruolo"] == "assistant":
            st.rerun()  # ridisegna la chat dalla cronologia (senza i suggerimenti iniziali)

    with st.expander("🔎 Che cosa sa l'assistente (dati inviati)"):
        st.code(contesto_app(), language=None)


# --------------------------------------------------------------------------
# Verifica nome di un vino (usata da "Nuova bottiglia" nella Cantina)
# --------------------------------------------------------------------------
def configurato() -> bool:
    return bool(leggi_config().get("chiave"))


def verifica_vino(cantina: str, vino: str, annata: str, titoli_web: list[str], tipologie: list[str]) -> dict:
    """Chiede al modello se produttore e denominazione sono scritti correttamente.
    Ritorna {corretto, cantina, vino, tipologia, denominazione, commento}."""
    cfg = leggi_config()
    if not cfg.get("chiave"):
        raise ErroreAI("Assistente AI non configurato.")
    prove = "\n".join(f"- {t}" for t in titoli_web[:10]) or "(nessun risultato web)"
    domanda = f"""Controlla i dati di un vino che sto registrando in cantina.
Cantina/produttore inserito: {cantina}
Vino/denominazione inserito: {vino}
Annata: {annata or 'non indicata'}

Titoli dei primi risultati di una ricerca web con questi dati (possono aiutarti):
{prove}

Verifica che il nome del produttore e il nome del vino/denominazione siano scritti correttamente
(maiuscole, accenti, nome ufficiale, DOC/DOCG/IGT corretta, eventuale cru o "Riserva") e che il vino esista
per quel produttore. Non cambiare l'annata. Se è già tutto corretto, ripeti gli stessi valori.
Rispondi SOLO con un oggetto JSON, senza altro testo, con queste chiavi:
{{"corretto": true/false, "cantina": "nome corretto del produttore", "vino": "nome corretto del vino",
"tipologia": una tra {json.dumps(tipologie, ensure_ascii=False)}, "denominazione": "es. Barolo DOCG",
"commento": "spiegazione breve in italiano di cosa hai corretto o perché è corretto; dì se non sei sicuro"}}"""
    sistema = "Sei un esperto sommelier e conosci i produttori e le denominazioni di vino di tutto il mondo."
    storia = [{"ruolo": "user", "testo": domanda}]
    testo, modello = _con_scadenza(_chiedi_claude if cfg.get("fornitore") == "anthropic" else _chiedi_gemini,
                                   cfg, sistema, storia)
    m = re.search(r"\{.*\}", testo, re.S)
    if not m:
        raise ErroreAI("Risposta non leggibile.")
    try:
        dati = json.loads(m.group(0))
    except ValueError as e:
        raise ErroreAI("Risposta non leggibile.") from e
    dati["modello"] = modello
    return dati
