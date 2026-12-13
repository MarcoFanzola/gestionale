"""
avvio_cloud.py - Avvio della versione online (Render).

1. Scrive .streamlit/secrets.toml con le impostazioni dell'accesso Google, prese dalle
   variabili d'ambiente di Render (così nessun segreto finisce nel codice su GitHub).
2. Avvia Streamlit sulla porta indicata da Render.
"""
from __future__ import annotations

import os
import sys
from pathlib import Path

BASE = Path(__file__).resolve().parent


def _toml(valore: str) -> str:
    return '"' + valore.replace("\\", "\\\\").replace('"', '\\"') + '"'


def scrivi_segreti() -> None:
    richieste = ("AUTH_REDIRECT_URI", "AUTH_COOKIE_SECRET", "AUTH_CLIENT_ID", "AUTH_CLIENT_SECRET")
    mancanti = [k for k in richieste if not os.environ.get(k)]
    if mancanti:
        print("ATTENZIONE: mancano le variabili", ", ".join(mancanti), "- l'accesso con Google non funzionerà.",
              flush=True)
        return
    righe = [
        "[auth]",
        f"redirect_uri = {_toml(os.environ['AUTH_REDIRECT_URI'])}",
        f"cookie_secret = {_toml(os.environ['AUTH_COOKIE_SECRET'])}",
        f"client_id = {_toml(os.environ['AUTH_CLIENT_ID'])}",
        f"client_secret = {_toml(os.environ['AUTH_CLIENT_SECRET'])}",
        'server_metadata_url = "https://accounts.google.com/.well-known/openid-configuration"',
    ]
    cartella = BASE / ".streamlit"
    cartella.mkdir(exist_ok=True)
    (cartella / "secrets.toml").write_text("\n".join(righe) + "\n", encoding="utf-8")


def main() -> None:
    scrivi_segreti()
    dati = Path(os.environ.get("GESTIONALE_DATI", BASE))
    dati.mkdir(parents=True, exist_ok=True)
    porta = os.environ.get("PORT", "8501")
    os.chdir(BASE)
    os.execvp(sys.executable, [sys.executable, "-m", "streamlit", "run", "app.py",
                               "--server.port", porta, "--server.address", "0.0.0.0",
                               "--server.headless", "true"])


if __name__ == "__main__":
    main()
