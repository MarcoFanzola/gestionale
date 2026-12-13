"""
Collegamenti di Windows (menu Start e desktop) creati da Windows stesso.

All'avvio dell'app (una volta per server) crea o aggiorna:
  - Menu Start  > Gestionale  (cercabile col tasto Windows, si può "Aggiungere a Start")
  - Desktop     > Gestionale
Il collegamento avvia Gestionale.pyw con pythonw.exe (nessuna finestra nera), che apre
l'app in una finestra dedicata. I percorsi sono ricavati sul momento: nulla di scritto a mano.
"""
from __future__ import annotations

import os
import subprocess
import sys
import threading
from pathlib import Path

BASE = Path(__file__).resolve().parent
NOME = "Gestionale"
DESCRIZIONE = "Gestionale personale: cantina vini, scadenze, budget, documenti"
LOG = BASE / "log" / "collegamenti.log"


def _ps_str(s: str) -> str:
    return "'" + str(s).replace("'", "''") + "'"


def crea() -> str:
    if os.name != "nt":
        return "non Windows: nessun collegamento"
    pythonw = Path(sys.executable).with_name("pythonw.exe")
    if not pythonw.exists():
        pythonw = Path(sys.executable)
    lanciatore = BASE / "Gestionale.pyw"
    icona = BASE / "gestionale.ico"
    start = Path(os.environ["APPDATA"]) / "Microsoft" / "Windows" / "Start Menu" / "Programs"
    script = f"""
$ErrorActionPreference = 'Stop'
$sh = New-Object -ComObject WScript.Shell
$cartelle = @({_ps_str(start)}, [Environment]::GetFolderPath('Desktop'))
foreach ($c in $cartelle) {{
  $l = $sh.CreateShortcut((Join-Path $c {_ps_str(NOME + '.lnk')}))
  $l.TargetPath = {_ps_str(pythonw)}
  $l.Arguments = {_ps_str('"' + str(lanciatore) + '"')}
  $l.WorkingDirectory = {_ps_str(BASE)}
  $l.IconLocation = {_ps_str(str(icona) + ',0')}
  $l.Description = {_ps_str(DESCRIZIONE)}
  $l.WindowStyle = 1
  $l.Save()
  Write-Output ('ok: ' + $l.FullName)
}}
"""
    r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
                        "-Command", script], capture_output=True, text=True, timeout=60,
                       creationflags=0x08000000)
    return (r.stdout + r.stderr).strip()


def assicura_in_background() -> None:
    """Non rallenta l'avvio: lavora in un thread e scrive l'esito in log/collegamenti.log."""
    def lavoro():
        try:
            esito = crea()
        except Exception as e:  # mai bloccare l'app per un collegamento
            esito = f"errore: {e}"
        try:
            LOG.parent.mkdir(exist_ok=True)
            LOG.write_text(esito, encoding="utf-8")
        except OSError:
            pass
    threading.Thread(target=lavoro, daemon=True).start()
