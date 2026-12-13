"""
scambio.py - Pagina di scambio dati con le attività automatiche di Claude.

Si apre con  <indirizzo app>/?scambio=1  (dopo l'accesso con Google, come il resto dell'app).
- Mostra in formato JSON l'elenco dei vini da valutare e le fasi di vita attuali.
- Permette di caricare i risultati: file JSON (o testo incollato) con
    * "valori"  -> valori di mercato (stesso formato dei file risultati_*.json)
    * "vini" con "fasi" -> fasi di vita (sostituisce fasi_vita.json, dopo una copia di sicurezza)
Le attività leggono e caricano tutto tramite il browser: nessun file passa più dal PC.
"""
from __future__ import annotations

import json
import shutil
from datetime import datetime

import streamlit as st

from modules import _vini_fasi as fv
from modules import _vini_valori as vm

ESITO = "ESITO IMPORTAZIONE"


def _ora() -> str:
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def importa_json(testo: str, nome: str = "") -> str:
    """Riconosce il tipo di dati e li importa. -> messaggio di esito (ValueError se non valido)."""
    try:
        dati = json.loads(testo)
    except ValueError as e:
        raise ValueError(f"{nome or 'Testo'}: non è un JSON valido ({e}).") from e
    if not isinstance(dati, dict):
        raise ValueError("Il JSON deve essere un oggetto { ... }.")

    if isinstance(dati.get("valori"), list):
        validi = [v for v in dati["valori"] if isinstance(v, dict) and v.get("chiave")]
        if not validi:
            raise ValueError("Nessun valore con 'chiave' da importare.")
        vm.CARTELLA.mkdir(parents=True, exist_ok=True)
        (vm.CARTELLA / f"risultati_{_ora()}.json").write_text(json.dumps(dati, ensure_ascii=False, indent=1),
                                                             encoding="utf-8")
        n = vm.importa_risultati()
        vm.scrivi_elenco()
        return f"valori di mercato importati: {n}"

    if isinstance(dati.get("vini"), list):
        voci = [v for v in dati["vini"] if isinstance(v, dict)]
        if not voci or not all(v.get("chiave") and isinstance(v.get("fasi"), dict) for v in voci):
            raise ValueError("Ogni voce di 'vini' deve avere 'chiave' e 'fasi'.")
        fv.CARTELLA_FASI.mkdir(parents=True, exist_ok=True)
        if fv.FILE_FASI.exists():
            copie = fv.CARTELLA_FASI / "copie"
            copie.mkdir(exist_ok=True)
            shutil.copy2(fv.FILE_FASI, copie / f"fasi_vita_{_ora()}.json")
        fv.FILE_FASI.write_text(json.dumps(dati, ensure_ascii=False, indent=1), encoding="utf-8")
        st.cache_data.clear()
        n_viniou = sum(1 for v in voci if v.get("fonte") == "Viniou")
        return f"fasi di vita aggiornate: {len(voci)} vini ({n_viniou} da Viniou, {len(voci) - n_viniou} stime)"

    raise ValueError("Tipo di dati non riconosciuto: serve 'valori' (valori di mercato) o 'vini' (fasi di vita).")


def render() -> None:
    st.title("🔄 Scambio dati con le attività automatiche")
    st.caption("Pagina usata dalle attività pianificate di Claude (valore di mercato e Viniou). "
               "Non serve usarla a mano. [Torna all'app](./)")

    vm.scrivi_elenco()
    stato = vm.stato_aggiornamenti()
    elenco = {"generato_il": datetime.now().isoformat(timespec="seconds"),
              "ultimo_aggiornamento_valori": stato.get("web"),
              "richiesta_aggiornamento_il": stato.get("richiesta"),
              "vini": vm.vini_da_valutare()}

    st.subheader("1 · Elenco vini da valutare (vini_da_valutare.json)")
    st.code(json.dumps(elenco, ensure_ascii=False, indent=1), language="json")

    st.subheader("2 · Fasi di vita attuali (fasi_vita.json)")
    st.code(json.dumps(fv.carica(), ensure_ascii=False, indent=1), language="json")

    st.subheader("3 · Carica i risultati")
    esiti, errori = [], []
    caricati = st.file_uploader("File JSON dei risultati", type=["json"], accept_multiple_files=True,
                                key="scambio_file")
    for f in caricati or []:
        chiave = f"_scambio_fatto_{f.file_id}"
        if st.session_state.get(chiave):
            esiti.append(st.session_state[chiave])
            continue
        try:
            msg = importa_json(f.getvalue().decode("utf-8"), f.name)
            st.session_state[chiave] = f"{f.name}: {msg}"
            esiti.append(st.session_state[chiave])
        except (ValueError, UnicodeDecodeError) as e:
            errori.append(str(e))
    with st.form("scambio_testo", clear_on_submit=True):
        testo = st.text_area("…oppure incolla qui il JSON dei risultati", height=160, key="scambio_area")
        if st.form_submit_button("Importa il testo incollato") and testo.strip():
            try:
                esiti.append("testo incollato: " + importa_json(testo))
            except ValueError as e:
                errori.append(str(e))
    for e in esiti:
        st.success(f"{ESITO}: OK – {e}")
    for e in errori:
        st.error(f"{ESITO}: ERRORE – {e}")
