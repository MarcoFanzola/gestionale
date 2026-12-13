"""Modulo segnaposto: Assicurazioni, Scadenze e Carte (in preparazione)."""
import streamlit as st

MODULE_INFO = {
    "titolo": "Assicurazioni, Scadenze e Carte",
    "icona": "🛡️",
    "ordine": 20,
    "categorie_documenti": ["Assicurazioni", "Carte e documenti personali", "Scadenze"],
}

FUNZIONALITA_PREVISTE = ["Polizze con premi e date di rinnovo", "Scadenzario con avvisi", "Carte di credito, documenti d'identità e relative scadenze"]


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
