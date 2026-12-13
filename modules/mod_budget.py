"""Modulo segnaposto: Budget Mensile e Investimenti (in preparazione)."""
import streamlit as st

MODULE_INFO = {
    "titolo": "Budget Mensile e Investimenti",
    "icona": "💶",
    "ordine": 30,
    "categorie_documenti": ["Estratti conto", "Investimenti", "Ricevute e scontrini"],
}

FUNZIONALITA_PREVISTE = ["Entrate e uscite per categoria", "Budget mensile vs speso", "Portafoglio investimenti"]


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
