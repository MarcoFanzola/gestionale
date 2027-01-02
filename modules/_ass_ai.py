"""
Lettura automatica di polizze e informative con l'assistente AI già configurato
(Claude o Gemini, vedi mod_assistente). I PDF vengono inviati al servizio scelto,
che restituisce i dati della polizza e l'elenco delle coperture in JSON.
"""
from __future__ import annotations

import base64
import json
import re
import time
import urllib.error
import urllib.request

from . import mod_assistente as ai

TIMEOUT = 120           # attesa massima per una singola risposta
TEMPO_MAX = 200         # attesa massima complessiva (tentativi compresi)
_stato = {"fine": 0.0, "avanzamento": None}
MAX_MB = 30

AREE = [
    "Rimborso spese mediche", "Ricovero e interventi", "Visite e diagnostica", "Odontoiatria",
    "Infortuni", "Invalidità permanente", "Caso morte (vita)", "Long Term Care / non autosufficienza",
    "Malattie gravi", "Diaria e inabilità temporanea",
    "RC privata / capofamiglia", "Tutela legale", "Casa e abitazione", "Auto e veicoli",
    "Viaggio: spese mediche all'estero", "Viaggio: annullamento", "Viaggio: bagaglio",
    "Viaggio: ritardo o cancellazione volo", "Viaggio: infortuni in viaggio", "Noleggio auto",
    "Acquisti protetti e garanzia estesa", "Furto e uso fraudolento carte", "Assistenza",
    "Previdenza", "Altro",
]

ISTRUZIONI = f"""Sei un esperto assicurativo italiano. Ricevi uno o più documenti (polizza, certificato,
condizioni di assicurazione, informativa di una carta di credito o di un piano aziendale) che riguardano
la STESSA copertura. L'assicurato di interesse è Marco Fanzola.

Estrai i dati e rispondi SOLO con un oggetto JSON valido, senza testo prima o dopo, con questa struttura:
{{
  "compagnia": "compagnia che assicura (es. Generali, Allianz, AXA)",
  "prodotto": "nome commerciale del prodotto o del piano",
  "numero": "numero di polizza/convenzione o null",
  "tipo": "Personale" | "Aziendale" | "Carta di credito",
  "contraente": "chi ha stipulato la polizza (es. Marco Fanzola, il datore di lavoro, la banca)",
  "assicurati": "persone coperte, separate da virgola",
  "ramo": "breve descrizione (es. Sanitaria, Infortuni, Vita, Multirischio casa, Viaggio)",
  "premio_annuo": numero in euro o null (se aziendale o incluso nella carta: null),
  "frazionamento": "Annuale" | "Semestrale" | "Trimestrale" | "Mensile" | "Unico" | null,
  "decorrenza": "AAAA-MM-GG" o null,
  "scadenza": "AAAA-MM-GG" della prossima scadenza/ricorrenza annua indicata, o null,
  "durata_mesi": durata di ogni periodo di rinnovo in mesi (di solito 12) o null,
  "tacito_rinnovo": true | false | null,
  "preavviso_giorni": giorni di preavviso per la disdetta (es. 30, 60) o null,
  "modalita_disdetta": "come e a chi inviare la disdetta (PEC, raccomandata, indirizzo)" o null,
  "note": "al massimo 2-3 frasi con ciò che è importante sapere (esclusioni rilevanti, condizioni per
           l'attivazione, es. 'valida solo se il viaggio è pagato con la carta')",
  "coperture": [
    {{"area": una tra {json.dumps(AREE, ensure_ascii=False)},
      "garanzia": "nome della garanzia come nel documento",
      "massimale": "massimale o somma assicurata, in breve (es. '150.000 € per anno', '5 volte la RAL')",
      "franchigia": "franchigia/scoperto in breve o null",
      "note": "condizioni essenziali in una frase o null"}}
  ]
}}
Regole:
- Elenca TUTTE le garanzie principali prestate, una per riga; non inventare nulla che non sia nei documenti.
- Le date in formato AAAA-MM-GG. Gli importi come numeri (punto decimale).
- Se la polizza è stipulata da un'azienda per i dipendenti, tipo = "Aziendale".
- Se le coperture derivano da una carta di credito, tipo = "Carta di credito" e premio_annuo = null.
- Se un dato manca, usa null.
"""


class ErroreLettura(Exception):
    pass


def configurato() -> dict | None:
    cfg = ai.leggi_config()
    return cfg if cfg.get("chiave") else None


def _avvisa(testo: str) -> None:
    if _stato["avanzamento"]:
        try:
            _stato["avanzamento"](testo)
        except Exception:
            pass


def _restante() -> float:
    return _stato["fine"] - time.monotonic() if _stato["fine"] else TIMEOUT


def _pausa(secondi: float) -> None:
    if _restante() < secondi + 20:
        raise ErroreLettura("TMO: tempo esaurito")
    time.sleep(secondi)


def _post(url: str, corpo: dict, intestazioni: dict) -> dict:
    attesa = min(TIMEOUT, _restante())
    if attesa < 15:
        raise ErroreLettura("TMO: tempo esaurito")
    req = urllib.request.Request(url, data=json.dumps(corpo).encode("utf-8"), method="POST",
                                 headers={"Content-Type": "application/json", **intestazioni})
    try:
        with urllib.request.urlopen(req, timeout=attesa) as r:
            return json.loads(r.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        try:
            dett = json.loads(e.read().decode("utf-8"))
            msg = (dett.get("error") or {}).get("message") or str(dett)
        except Exception:
            msg = e.reason
        raise ErroreLettura(f"{e.code}: {msg}") from e
    except urllib.error.URLError as e:
        if isinstance(e.reason, TimeoutError):
            raise ErroreLettura("TMO: nessuna risposta in tempo") from e
        raise ErroreLettura(f"Connessione non riuscita: {e.reason}") from e
    except (TimeoutError, OSError) as e:
        raise ErroreLettura("TMO: nessuna risposta in tempo") from e


def _json(testo: str) -> dict:
    t = re.sub(r"^```(?:json)?|```$", "", testo.strip(), flags=re.M).strip()
    i, j = t.find("{"), t.rfind("}")
    if i < 0 or j < 0:
        raise ErroreLettura("Il servizio AI non ha restituito dati leggibili.")
    try:
        return json.loads(t[i:j + 1])
    except ValueError as e:
        raise ErroreLettura("Il servizio AI ha restituito dati incompleti: riprova.") from e


SOVRACCARICO = ("500", "502", "503", "504", "529", "TMO")


def _con_riprova(*args):
    for tentativo in range(3):
        _avvisa(f"Invio i documenti a Claude (tentativo {tentativo + 1} di 3)…")
        try:
            return _post(*args)
        except ErroreLettura as e:
            if str(e)[:3] not in SOVRACCARICO:
                raise
            if tentativo == 2 or _restante() < 40:
                raise ErroreLettura("Il servizio AI è sovraccarico o lento in questo momento: "
                                    "riprova tra qualche minuto.") from e
            _avvisa("Il servizio è occupato: riprovo tra qualche secondo…")
            _pausa(6 * (tentativo + 1))


def _claude(cfg: dict, documenti: list[tuple[str, bytes]], istruzioni: str = ISTRUZIONI,
            richiesta: str = "Estrai i dati di questa copertura nel formato richiesto.") -> str:
    contenuto = [{"type": "document", "title": nome,
                  "source": {"type": "base64", "media_type": "application/pdf",
                             "data": base64.b64encode(dati).decode()}} for nome, dati in documenti]
    contenuto.append({"type": "text", "text": richiesta})
    ris = _con_riprova("https://api.anthropic.com/v1/messages",
                {"model": cfg.get("modello") or ai.FORNITORI["anthropic"]["modello"], "max_tokens": 8000,
                 "system": istruzioni, "messages": [{"role": "user", "content": contenuto}]},
                {"x-api-key": cfg["chiave"], "anthropic-version": "2023-06-01"})
    return "".join(b.get("text", "") for b in ris.get("content", []) if b.get("type") == "text")


def _gemini(cfg: dict, documenti: list[tuple[str, bytes]], istruzioni: str = ISTRUZIONI,
            richiesta: str = "Estrai i dati di questa copertura nel formato richiesto.") -> str:
    parti = [{"inline_data": {"mime_type": "application/pdf", "data": base64.b64encode(d).decode()}}
             for _, d in documenti]
    parti.append({"text": richiesta})
    corpo = {"system_instruction": {"parts": [{"text": istruzioni}]},
             "contents": [{"role": "user", "parts": parti}],
             "generationConfig": {"temperature": 0.1, "maxOutputTokens": 16384,
                                  "responseMimeType": "application/json"}}
    modelli = [cfg.get("modello")] if cfg.get("modello") else []
    modelli += [m for m in cfg.get("modelli_gemini", []) if m not in modelli] or [ai.FORNITORI["gemini"]["modello"]]
    ultimo = None
    for modello in modelli[:4]:
        for tentativo in range(3):
            if _restante() < 20:
                break
            _avvisa(f"Leggo con {modello} (tentativo {tentativo + 1})…")
            try:
                ris = _post(f"https://generativelanguage.googleapis.com/v1beta/models/{modello}:generateContent",
                            corpo, {"x-goog-api-key": cfg["chiave"]})
            except ErroreLettura as e:
                ultimo = e
                codice = str(e)[:3]
                if codice in SOVRACCARICO and codice != "TMO" and tentativo < 2 and _restante() > 60:
                    _avvisa(f"{modello} è occupato: riprovo tra qualche secondo…")
                    time.sleep(6 * (tentativo + 1))      # modello sovraccarico: riprova tra poco
                    continue
                if codice in ("429", "404", "400", "403", *SOVRACCARICO):
                    break                                # passa al modello successivo
                raise
            cand = (ris.get("candidates") or [{}])[0]
            testo = "".join(p.get("text", "") for p in (cand.get("content") or {}).get("parts", [])
                            if not p.get("thought"))
            if testo.strip():
                return testo
            ultimo = ErroreLettura(f"Risposta vuota ({cand.get('finishReason', 'motivo sconosciuto')}).")
            break
    if ultimo and str(ultimo)[:3] in SOVRACCARICO:
        raise ErroreLettura("Gemini è sovraccarico o troppo lento in questo momento (succede nel piano "
                            "gratuito): riprova tra qualche minuto.")
    raise ultimo or ErroreLettura("Nessun modello Gemini disponibile.")


def normalizza(d: dict) -> dict:
    """Rende sicuri i tipi dei campi restituiti dall'AI."""
    def num(x):
        try:
            if x in (None, ""):
                return None
            if isinstance(x, (int, float)):
                return float(x)
            s = str(x).replace("€", "").replace(" ", "")
            if "," in s:                       # formato italiano 1.250,50
                s = s.replace(".", "").replace(",", ".")
            return float(s)
        except ValueError:
            return None

    def data(x):
        return x if isinstance(x, str) and re.fullmatch(r"\d{4}-\d{2}-\d{2}", x) else None

    def testo(x):
        return str(x).strip() if x not in (None, "", "null") else ""

    tipo = d.get("tipo") if d.get("tipo") in ("Personale", "Aziendale", "Carta di credito") else "Personale"
    out = {k: testo(d.get(k)) for k in ("compagnia", "prodotto", "numero", "contraente", "assicurati",
                                          "ramo", "frazionamento", "modalita_disdetta", "note")}
    out.update(tipo=tipo, premio_annuo=num(d.get("premio_annuo")), decorrenza=data(d.get("decorrenza")),
               scadenza=data(d.get("scadenza")),
               durata_mesi=int(num(d.get("durata_mesi")) or 12),
               tacito_rinnovo=bool(d.get("tacito_rinnovo")) if d.get("tacito_rinnovo") is not None else None,
               preavviso_giorni=int(num(d.get("preavviso_giorni"))) if num(d.get("preavviso_giorni")) else None)
    cop = []
    for c in d.get("coperture") or []:
        if not isinstance(c, dict) or not testo(c.get("garanzia")):
            continue
        area = c.get("area") if c.get("area") in AREE else "Altro"
        cop.append({"area": area, "garanzia": testo(c.get("garanzia")), "massimale": testo(c.get("massimale")),
                    "franchigia": testo(c.get("franchigia")), "note": testo(c.get("note"))})
    out["coperture"] = cop
    return out


def leggi_documenti(documenti: list[tuple[str, bytes]], istruzioni: str, richiesta: str,
                    avanzamento=None) -> dict:
    """Invia i PDF al servizio AI configurato con le istruzioni date e ritorna il JSON della risposta."""
    cfg = configurato()
    if not cfg:
        raise ErroreLettura("Assistente AI non configurato.")
    if sum(len(d) for _, d in documenti) > MAX_MB * 1024 * 1024:
        raise ErroreLettura(f"I file superano {MAX_MB} MB in totale: carica solo le parti essenziali.")
    _stato.update(fine=time.monotonic() + TEMPO_MAX, avanzamento=avanzamento)
    try:
        funzione = _claude if cfg.get("fornitore") == "anthropic" else _gemini
        testo = funzione(cfg, documenti, istruzioni, richiesta)
    finally:
        _stato.update(fine=0.0, avanzamento=None)
    return _json(testo)


def leggi_polizza(documenti: list[tuple[str, bytes]], avanzamento=None) -> dict:
    """documenti: [(nome_file, contenuto_pdf)]. Ritorna i dati normalizzati."""
    return normalizza(leggi_documenti(documenti, ISTRUZIONI,
                                      "Estrai i dati di questa copertura nel formato richiesto.", avanzamento))
