"""
MODELLO PER UN NUOVO MODULO
===========================
1. Copia questo file in modules/ con un nome che NON inizi con "_"
   (es. modules/mod_auto.py).
2. Modifica MODULE_INFO, init_db() e render().
3. Riavvia l'app: il modulo compare da solo nel menu laterale.

I file che iniziano con "_" (come questo) vengono ignorati dal menu.
"""
import streamlit as st

import database as db

MODULE_INFO = {
    "titolo": "Nuovo modulo",          # testo nel menu
    "icona": "🧩",                     # emoji nel menu
    "ordine": 90,                      # posizione nel menu (più basso = più in alto)
    # Categorie proposte nell'Inbox da mobile per archiviare i documenti:
    "categorie_documenti": ["Nuovo modulo"],
}

# Prefissa le tabelle con il nome del modulo per evitare collisioni.
SCHEMA = """
CREATE TABLE IF NOT EXISTS nuovo_elementi (
    id     INTEGER PRIMARY KEY AUTOINCREMENT,
    nome   TEXT NOT NULL,
    creato TEXT DEFAULT (datetime('now','localtime'))
);
"""


def init_db(conn):
    """Chiamata all'avvio: crea/aggiorna le tabelle del modulo."""
    conn.executescript(SCHEMA)


def render():
    st.title(f"{MODULE_INFO['icona']} {MODULE_INFO['titolo']}")
    with st.form("nuovo_form", clear_on_submit=True):
        nome = st.text_input("Nome")
        if st.form_submit_button("Aggiungi") and nome:
            db.esegui("INSERT INTO nuovo_elementi (nome) VALUES (?)", (nome,))
    # Usa chiavi (key=...) con un prefisso proprio del modulo per i widget.
    st.dataframe(db.leggi_df("SELECT * FROM nuovo_elementi ORDER BY id DESC"), hide_index=True)
