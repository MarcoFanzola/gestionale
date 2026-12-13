"""Modulo segnaposto: Documenti e Pratiche Pending (in preparazione)."""
import streamlit as st

MODULE_INFO = {
    "titolo": "Documenti e Pratiche Pending",
    "icona": "📂",
    "ordine": 40,
    "categorie_documenti": ["Pratiche pending", "Documenti vari"],
}

FUNZIONALITA_PREVISTE = ["Elenco pratiche aperte con stato e prossima azione", "Collegamento ai documenti archiviati dall'inbox", "Promemoria"]


def init_db(conn):
    # Le tabelle di questo modulo verranno create qui quando sarà implementato.
    pass


def render():
    st.title(f"{MODULE_INFO['icona']} {MODULE_INFO['titolo']}")
    st.info("🚧 **Modulo in preparazione.** Sarà sviluppato in uno dei prossimi step.")
    st.markdown("**Funzionalità previste:**")
    for voce in FUNZIONALITA_PREVISTE:
        st.markdown(f"- {voce}")
    st.caption("I documenti di questo modulo si possono già smistare dall'📥 Inbox da mobile "
               "nelle categorie: " + ", ".join(MODULE_INFO["categorie_documenti"]))
