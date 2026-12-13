"""
Avvio del Gestionale personale (senza finestra nera).

Si apre con pythonw.exe (dal collegamento nel menu Start):
- se l'app è già in esecuzione, apre soltanto la finestra;
- altrimenti avvia il server Streamlit in background, mostra una piccola
  schermata "Avvio in corso…" e poi apre l'app in una finestra dedicata
  (Edge o Chrome in modalità app, senza barre del browser).
Per chiudere il server: pulsante "⏻ Chiudi l'app" nel menu laterale (Sistema).
Usa solo percorsi relativi a questa cartella.
"""
from __future__ import annotations

import os
import shutil
import socket
import subprocess
import sys
import threading
import time
import webbrowser
from pathlib import Path

BASE = Path(__file__).resolve().parent
PORTA = 8501
URL = f"http://localhost:{PORTA}"
LOG = BASE / "log" / "avvio.log"
NESSUNA_FINESTRA = 0x08000000  # CREATE_NO_WINDOW


def server_attivo() -> bool:
    try:
        with socket.create_connection(("127.0.0.1", PORTA), timeout=0.5):
            return True
    except OSError:
        return False


def avvia_server() -> None:
    eseguibile = Path(sys.executable)
    python = eseguibile.with_name("python.exe")
    if not python.exists():
        python = eseguibile
    LOG.parent.mkdir(exist_ok=True)
    log = open(LOG, "w", encoding="utf-8")
    subprocess.Popen(
        [str(python), "-m", "streamlit", "run", str(BASE / "app.py"),
         "--server.headless", "true", "--server.port", str(PORTA)],
        cwd=str(BASE), stdout=log, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL,
        creationflags=NESSUNA_FINESTRA if os.name == "nt" else 0)


def trova_browser() -> str | None:
    candidati = []
    for var in ("PROGRAMFILES(X86)", "PROGRAMFILES", "LOCALAPPDATA"):
        radice = os.environ.get(var)
        if radice:
            candidati += [Path(radice) / "Microsoft/Edge/Application/msedge.exe",
                          Path(radice) / "Google/Chrome/Application/chrome.exe"]
    for c in candidati:
        if c.exists():
            return str(c)
    return shutil.which("msedge") or shutil.which("chrome")


def apri_finestra() -> None:
    browser = trova_browser()
    if browser:
        try:
            # profilo dedicato: la finestra dell'app è un processo separato, così le opzioni valgono sempre
            # (niente proposta di traduzione, niente schermate di benvenuto)
            profilo = Path(os.environ.get("LOCALAPPDATA", str(BASE))) / "Gestionale" / "finestra_app"
            subprocess.Popen([browser, f"--app={URL}", "--window-size=1500,950", f"--user-data-dir={profilo}",
                              "--lang=it", "--disable-features=Translate,TranslateUI,msTranslate,msEdgeTranslate",
                              "--no-first-run", "--no-default-browser-check", "--disable-sync"],
                             creationflags=NESSUNA_FINESTRA if os.name == "nt" else 0)
            return
        except OSError:
            pass
    webbrowser.open(URL)


def attendi_server(secondi: int = 90) -> bool:
    fine = time.time() + secondi
    while time.time() < fine:
        if server_attivo():
            time.sleep(1.0)  # lascia a Streamlit il tempo di finire l'avvio
            return True
        time.sleep(0.4)
    return False


def con_schermata_avvio(lavoro) -> None:
    """Esegue lavoro() mostrando una piccola finestra di attesa (se tkinter è disponibile)."""
    try:
        import tkinter as tk
    except Exception:
        lavoro()
        return
    root = tk.Tk()
    root.overrideredirect(True)
    root.attributes("-topmost", True)
    w, h = 380, 130
    root.geometry(f"{w}x{h}+{(root.winfo_screenwidth() - w) // 2}+{(root.winfo_screenheight() - h) // 2}")
    sfondo = "#1b2440"
    root.configure(bg=sfondo)
    try:
        root.iconbitmap(str(BASE / "gestionale.ico"))
    except Exception:
        pass
    riquadro = tk.Frame(root, bg=sfondo, highlightthickness=1, highlightbackground="#3a4770")
    riquadro.pack(fill="both", expand=True)
    try:
        img = tk.PhotoImage(file=str(BASE / "assets" / "icona_72.png"))
        tk.Label(riquadro, image=img, bg=sfondo).pack(side="left", padx=(22, 14))
        root._img = img  # evita che l'immagine venga eliminata
    except Exception:
        pass
    testi = tk.Frame(riquadro, bg=sfondo)
    testi.pack(side="left", fill="y", pady=30)
    tk.Label(testi, text="Gestionale personale", fg="#f3efe6", bg=sfondo,
             font=("Segoe UI Semibold", 15)).pack(anchor="w")
    stato = tk.Label(testi, text="Avvio in corso…", fg="#d8b45e", bg=sfondo, font=("Segoe UI", 10))
    stato.pack(anchor="w", pady=(4, 0))
    puntini = ["Avvio in corso", "Avvio in corso.", "Avvio in corso..", "Avvio in corso…"]
    esito = {}

    def esegui():
        try:
            esito["ok"] = lavoro()
        finally:
            esito["fine"] = True

    def controlla(i=0):
        if esito.get("fine"):
            if esito.get("ok") is False:
                stato.config(text="Avvio non riuscito: vedi log\\avvio.log", fg="#ff8a80")
                root.after(5000, root.destroy)
            else:
                root.after(600, root.destroy)
            return
        stato.config(text=puntini[i % 4])
        root.after(350, controlla, i + 1)

    threading.Thread(target=esegui, daemon=True).start()
    controlla()
    root.mainloop()


def url_online() -> str | None:
    """Se esiste versione_online.txt, il collegamento apre la versione online invece di quella sul PC."""
    f = BASE / "versione_online.txt"
    try:
        url = f.read_text(encoding="utf-8").strip().splitlines()[0].strip()
        return url if url.startswith("https://") else None
    except (OSError, IndexError):
        return None


def main() -> None:
    global URL
    os.chdir(BASE)
    online = url_online()
    if online:                 # l'app ora vive online: niente server sul PC
        URL = online
        apri_finestra()
        return
    if server_attivo():
        apri_finestra()
        return

    def lavoro():
        avvia_server()
        if attendi_server():
            apri_finestra()
            return True
        return False

    con_schermata_avvio(lavoro)


if __name__ == "__main__":
    main()
