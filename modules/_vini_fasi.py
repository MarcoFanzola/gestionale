"""
Fasi di vita dei vini (Gioventù, Maturità, Apice, Declino).

I dati stanno in fasi_vita/fasi_vita.json, separati dal database:
vengono letti da Viniou (sola lettura) da Claude e abbinati ai vini dell'app tramite
la stessa "chiave" usata per il valore di mercato (cantina|vino|annata|litri).
Il file inizia con "_" quindi non compare nel menu: è solo una libreria.
"""
from __future__ import annotations

import json
from datetime import date

import database as db

from . import _vini_valori as vm

CARTELLA_FASI = db.DATA_DIR / "fasi_vita"
FILE_FASI = CARTELLA_FASI / "fasi_vita.json"
FASI = ["Gioventù", "Maturità", "Apice", "Declino"]
COLORI_FASI = {"Gioventù": "#F2B441", "Maturità": "#4F8FF7", "Apice": "#25C59A", "Declino": "#F07A5A",
               "Oltre il declino": "#9E9E9E", "Non disponibile": "#BDBDBD"}
CONSIGLIO = {"Gioventù": "Da aspettare", "Maturità": "Si può bere", "Apice": "Momento migliore",
             "Declino": "Da bere presto", "Oltre il declino": "Da bere subito"}


def carica() -> dict:
    try:
        return json.loads(FILE_FASI.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {"vini": []}


def per_chiave() -> dict[str, dict]:
    """{chiave: voce}. Abbinamento di riserva per annata+formato+cantina se il nome è cambiato."""
    return {v["chiave"]: v for v in carica().get("vini", [])}


def trova(cantina, vino, annata, litri, indice: dict | None = None) -> dict | None:
    indice = indice if indice is not None else per_chiave()
    k = vm.chiave(cantina, vino, annata, litri)
    if k in indice:
        return indice[k]
    # riserva: stesso produttore (normalizzato), annata e formato
    c = vm._norm(cantina)
    cand = [v for v in indice.values()
            if vm._norm(v.get("annata")) == vm._norm(annata) and abs((v.get("litri") or .75) - (litri or .75)) < .01
            and (vm._norm(v.get("cantina")) in c or c in vm._norm(v.get("cantina")))]
    return cand[0] if len(cand) == 1 else None


def fase_attuale(voce: dict | None, anno: int | None = None) -> str:
    if not voce or not voce.get("fasi"):
        return "Non disponibile"
    anno = anno or date.today().year
    fasi = voce["fasi"]
    for nome in FASI:
        f = fasi.get(nome)
        if f and f["da"] <= anno <= f["a"]:
            return nome
        if f and nome == "Declino" and f.get("aperto") and anno > f["a"]:
            return "Declino"
    presenti = [n for n in FASI if n in fasi]
    if anno < fasi[presenti[0]]["da"]:
        return presenti[0]
    return "Oltre il declino"


def prossima_fase(voce: dict | None, anno: int | None = None) -> tuple[str, int] | None:
    if not voce:
        return None
    anno = anno or date.today().year
    for nome in FASI:
        f = voce["fasi"].get(nome)
        if f and f["da"] > anno:
            return nome, f["da"]
    return None


def testo_intervallo(f: dict | None) -> str:
    if not f:
        return ""
    return f"{f['da']}–{f['a']}{'+' if f.get('aperto') else ''}"


def html_barra(voce: dict, anno: int | None = None, altezza: int = 26) -> str:
    """Barra orizzontale delle fasi con il segnaposto 'Oggi' (stile Viniou)."""
    anno = anno or date.today().year
    fasi = [(n, voce["fasi"][n]) for n in FASI if n in voce["fasi"]]
    inizio = fasi[0][1]["da"]
    fine = fasi[-1][1]["a"] + (3 if fasi[-1][1].get("aperto") else 0) + 1
    tot = max(fine - inizio, 1)
    segmenti, etichette = "", ""
    for n, f in fasi:
        sx = (f["da"] - inizio) / tot * 100
        w = ((f["a"] + 1 + (3 if f.get("aperto") else 0)) - f["da"]) / tot * 100
        corrente = f["da"] <= anno <= f["a"] or (n == "Declino" and anno > f["a"] and f.get("aperto"))
        bordo = "box-shadow:inset 0 0 0 2px #333;" if corrente else ""
        segmenti += (f'<div style="position:absolute;left:{sx:.2f}%;width:{w:.2f}%;top:0;bottom:0;'
                     f'background:{COLORI_FASI[n]};opacity:{1 if corrente else .55};{bordo}"></div>')
        etichette += (f'<div style="position:absolute;left:{sx:.2f}%;width:{w:.2f}%;text-align:center;font-size:.72rem;'
                      f'line-height:1.2;color:#444"><b>{n}</b><br>{testo_intervallo(f)}</div>')
    oggi = ""
    if inizio <= anno <= fine:
        x = (anno + 0.5 - inizio) / tot * 100
        oggi = (f'<div style="position:absolute;left:{x:.2f}%;top:-16px;bottom:-4px;border-left:2px dashed #222"></div>'
                f'<div style="position:absolute;left:{x:.2f}%;top:-20px;transform:translateX(-50%);background:#222;'
                f'color:#fff;font-size:.65rem;padding:0 6px;border-radius:8px">Oggi</div>')
    return (f'<div style="position:relative;margin:24px 4px 6px;height:{altezza}px;border-radius:6px;overflow:visible">'
            f'<div style="position:absolute;inset:0;border-radius:6px;overflow:hidden">{segmenti}</div>{oggi}</div>'
            f'<div style="position:relative;height:34px;margin:0 4px 6px">{etichette}</div>')
