# Gestionale personale

App Streamlit modulare (cantina vini, scadenze, budget, documenti).

## Due modi di usarla, stesso codice
- **Online (Render)** – sempre accesa, da PC e telefono. Accesso con Google, riservato alle email
  in `GESTIONALE_UTENTI`. I dati stanno sul disco permanente di Render (`/var/data`).
  Configurazione in `render.yaml`; avvio con `avvio_cloud.py`.
- **Sul PC** – `Gestionale.pyw` (o `Avvia_Gestionale.bat`); i dati stanno nella cartella dell'app.

## Dati
I dati **non** sono nel codice né su GitHub (vedi `.gitignore`).
Menu *Sistema*: «Prepara il file con tutti i dati» (backup completo .zip) e
«Ripristina da un file di dati» (per trasferirli tra PC e versione online).

## Struttura
- `app.py` – menu e caricamento automatico dei moduli in `modules/` (i file che iniziano con `_` sono di supporto)
- `database.py` – SQLite e percorsi (`DATA_DIR` = cartella dei dati)
- `accesso.py`, `archivio_dati.py`, `avvio_cloud.py` – versione online
- `static/` – icone e manifest per installare l'app sul telefono
