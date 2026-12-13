"""
accesso.py - Accesso protetto per la versione online.

Sul PC (versione locale) non fa nulla. Online (GESTIONALE_CLOUD impostata):
- chiede l'accesso con Google (st.login, configurato da avvio_cloud.py);
- lascia entrare solo le email elencate in GESTIONALE_UTENTI (separate da virgola).
"""
from __future__ import annotations

import os

import streamlit as st

import database as db


def utenti_autorizzati() -> set[str]:
    return {e.strip().lower() for e in os.environ.get("GESTIONALE_UTENTI", "").split(",") if e.strip()}


def _pagina_benvenuto(icona) -> None:
    import base64
    img = ""
    if icona and icona.exists():
        img = (f'<img src="data:image/png;base64,{base64.b64encode(icona.read_bytes()).decode()}" '
               'width="88" style="border-radius:20px">')
    st.html(f"""<style>
      [data-testid="stSidebar"], [data-testid="stSidebarCollapsedControl"] {{ display: none; }}
    </style>
    <div style="text-align:center;margin:14vh auto 1.4rem;max-width:420px">
      {img}
      <div style="font-size:1.9rem;font-weight:600;margin-top:1rem">Gestionale personale</div>
      <div style="color:#6b6b6b;margin-top:.3rem">Cantina vini, scadenze, budget e documenti</div>
    </div>""")


def richiedi_accesso(icona=None) -> None:
    """Blocca la pagina finché l'utente non ha fatto l'accesso con un'email autorizzata."""
    if not db.IN_CLOUD:
        return
    consentiti = utenti_autorizzati()
    if not consentiti:
        st.error("Nessun utente autorizzato: imposta GESTIONALE_UTENTI su Render.")
        st.stop()
    if not st.user.get("is_logged_in", False):
        _pagina_benvenuto(icona)
        _, c, _ = st.columns([1, 1.2, 1])
        c.button("Accedi con Google", type="primary", on_click=st.login, width="stretch")
        st.stop()
    email = (st.user.get("email") or "").lower()
    if email not in consentiti:
        _pagina_benvenuto(icona)
        _, c, _ = st.columns([1, 1.2, 1])
        c.error(f"L'account {email} non è autorizzato a usare questa app.")
        c.button("Esci", on_click=st.logout, width="stretch")
        st.stop()


def pannello_utente() -> None:
    """Riga nel menu Sistema: chi è collegato e pulsante per uscire (solo online)."""
    if db.IN_CLOUD and st.user.get("is_logged_in", False):
        st.caption(f"Collegato come **{st.user.get('email', '')}**")
        st.button("🚪 Esci", on_click=st.logout, key="esci_account")
