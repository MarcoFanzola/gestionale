"""Controllo incrociato: confronta i movimenti degli estratti (carta e conto) con quelli già
registrati nell'app, propone di aggiungere quelli mancanti e classifica investimenti, tasse,
commissioni e giroconti.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date, timedelta

import pandas as pd

from modules import _pat_banche as banche
from modules import _pat_regole as regole

TOLLERANZA_GIORNI = 7


@dataclass
class MovBanca:
    data: date
    testo: str                 # descrizione originale della banca
    importo: float             # > 0 uscita, < 0 entrata / storno
    fonte: str                 # es. "Carta Fineco", "Conto Fineco"
    metodo: str                # metodo dell'app da usare se viene aggiunto
    metodi_match: tuple        # metodi dell'app con cui abbinarlo di preferenza
    descrizione: str = ""      # descrizione proposta per l'app
    categoria: str | None = None
    escluso: str | None = None  # motivo per cui non va confrontato (giroconto, saldo carta…)
    extra: dict = field(default_factory=dict)


# --------------------------------------------------------------------------
# Lettura degli estratti
# --------------------------------------------------------------------------
_PAESE = re.compile(r"\s+[A-Z]{3}$")


def _pulisci_esercente(testo: str) -> str:
    t = re.sub(r"\s+", " ", str(testo)).strip()
    t = _PAESE.sub("", t)                                    # "… Amsterdam NLD" -> "… Amsterdam"
    if re.match(r"amazon", t, re.I):
        return "AMAZON"
    t = re.sub(r"^(SumUp|Sum|SP)\s*\*?\s+|^(SumUp|Sum)\*", "", t, flags=re.I)
    t = re.sub(r"\*[A-Z0-9]{6,}", "", t)                      # codici d'ordine
    return t.upper().strip()[:70]


def e_carta_fineco(file) -> bool:
    try:
        file.seek(0)
        testa = pd.read_excel(file, header=None, nrows=12)
        file.seek(0)
    except Exception:
        return False
    return "Intestatario carta" in {str(c).strip() for c in testa.values.ravel()}


def leggi_carta_fineco(file) -> list[MovBanca]:
    file.seek(0)
    grezzo = pd.read_excel(file, header=None)
    riga = grezzo.index[grezzo[0].astype(str).str.strip() == "Intestatario carta"][0]
    file.seek(0)
    df = pd.read_excel(file, header=riga)
    df = df[df["Importo"].notna() & pd.to_datetime(df["Data operazione"], errors="coerce").notna()]
    out = []
    for _, r in df.iterrows():
        testo = str(r["Descrizione"])
        prelievo = str(r.get("Tipo operazione", "")).lower() == "prelievo" or testo.lower().startswith("prelevamento")
        m = MovBanca(data=pd.to_datetime(r["Data operazione"]).date(), testo=testo, importo=-float(r["Importo"]),
                     fonte="Carta Fineco", metodo="Bancomat" if prelievo else "Carta Fineco",
                     metodi_match=("Bancomat", "Carta Fineco") if prelievo else ("Carta Fineco",))
        if prelievo:
            m.descrizione, m.categoria = "PRELIEVO", "Contanti"
        else:
            m.descrizione = _pulisci_esercente(testo)
        out.append(m)
    return out


def leggi_conto_fineco(file) -> list[MovBanca]:
    """Tutti i movimenti del conto Fineco: uscite, entrate e (nell'export con «Trading» e «Carta di credito»)
    anche le spese della carta e le compravendite di titoli."""
    file.seek(0)
    grezzo = pd.read_excel(file, header=None)
    riga = grezzo.index[grezzo[0].astype(str).str.strip() == "Data_Operazione"][0]
    file.seek(0)
    df = pd.read_excel(file, header=riga)
    if "Stato" in df.columns:
        df = df[~df["Stato"].astype(str).str.contains("annull", case=False)]
    uscite = pd.to_numeric(df["Uscite"], errors="coerce").fillna(0)
    entrate = pd.to_numeric(df["Entrate"], errors="coerce").fillna(0)
    # gli accrediti sulla carta (storni dei negozi) servono ad annullare il relativo addebito
    df = df[(uscite != 0) | (entrate > 0)]
    out = []
    for _, r in df.iterrows():
        tipo = re.sub(r"\s+", " ", str(r["Descrizione"])).strip()
        completa = re.sub(r"\s+", " ", str(r.get("Descrizione_Completa", ""))).strip()
        u = pd.to_numeric(r["Uscite"], errors="coerce")
        importo = -float(u) if pd.notna(u) and u != 0 else -float(r["Entrate"])
        m = MovBanca(data=pd.to_datetime(r["Data_Operazione"]).date(), testo=f"{tipo} · {completa}",
                     importo=importo, fonte="Conto Fineco", metodo="Bonifico",
                     metodi_match=("Bonifico", "Conto Fineco"))
        if importo < 0 and not tipo.upper().startswith("MULTIFUNZIONE"):
            _classifica_entrata_conto(m, tipo, completa)
        else:
            _classifica_conto(m, tipo, completa)
        out.append(m)
    return _unisci_titoli(out)


def _classifica_entrata_conto(m: MovBanca, tipo: str, completa: str) -> None:
    """Entrate del conto Fineco: stesse regole dell'importazione (stipendio, rendite, rimborsi, giroconti…)."""
    desc, cat = banche._entrata(tipo, completa)
    m.descrizione = desc.upper()[:90]
    m.categoria = regole.categoria_rettifica(desc, entrata=True) or cat
    m.metodo, m.metodi_match = "Conto Fineco", ("Conto Fineco", "Bonifico", "Dossier titoli Fineco")
    if m.descrizione.startswith("VENDITA TITOLI - "):
        m.extra["titolo"] = m.descrizione[len("VENDITA TITOLI - "):]


def _unisci_titoli(movimenti: list[MovBanca]) -> list[MovBanca]:
    """Un ordine di titoli eseguito in più tranche (stesso giorno, stesso titolo) diventa un solo movimento,
    come nel dossier titoli."""
    out, per_titolo = [], {}
    for m in movimenti:
        titolo = m.extra.get("titolo")
        if not titolo:
            out.append(m)
            continue
        chiave = (m.data, titolo, m.importo > 0)
        if chiave in per_titolo:
            per_titolo[chiave].importo = round(per_titolo[chiave].importo + m.importo, 2)
        else:
            per_titolo[chiave] = m
            out.append(m)
    return out


def titolo_fineco(completa: str) -> str:
    """Nome del titolo o del fondo da 'Compravendita Titoli NEXI Qta/…' o 'Rata Pac: SIC CORE … LU0575777627 …'."""
    c = re.sub(r"\s+", " ", completa).strip()
    c = re.sub(r"^Compravendita Titoli\s*", "", c, flags=re.I)
    c = re.sub(r"\s*Qta/Val\.nom\..*$", "", c, flags=re.I)
    c = re.sub(r"^(Rata Pac|Acquisto|Sottoscrizione|Rimborso|Vendita)\s*:?\s*(SIC|SGR|FONDO)?\s*", "", c, flags=re.I)
    c = re.sub(r"\s*Mandato\s*:.*$|\s*Numero ordine.*$|\s*Cliente\s*:.*$", "", c, flags=re.I)
    return c.upper().strip()[:60]


def _beneficiario(completa: str) -> str:
    m = re.search(r"Beneficiario\s*:\s*(.+?)\s+IBAN", completa, re.I)
    return re.sub(r"\s+", " ", m[1]).strip() if m else ""


def _classifica_conto(m: MovBanca, tipo: str, completa: str) -> None:
    t = tipo.lower()
    if t.startswith("multifunzione") or t.startswith("carta di credito"):
        # export completo del conto: contiene anche le singole spese della carta di credito Fineco
        m.descrizione = _pulisci_esercente(completa or tipo)
        m.metodo, m.metodi_match = "Carta Fineco", ("Carta Fineco",)
        m.extra["carta"] = True
    elif t.startswith("compravendita titoli"):
        titolo = titolo_fineco(completa)
        m.descrizione, m.categoria = f"ACQUISTO TITOLI - {titolo}", "Investimenti"
        m.metodo = "Conto Fineco"
        m.metodi_match = ("Conto Fineco", "Dossier titoli Fineco", "Bonifico")
        m.extra["titolo"] = titolo
    elif t.startswith("acquisto fondi") or t.startswith("sottoscrizione"):
        titolo = titolo_fineco(completa)
        m.descrizione, m.categoria = f"SOTTOSCRIZIONE FONDO - {titolo}", "Investimenti"
        m.metodo = "Conto Fineco"
        m.metodi_match = ("Conto Fineco", "Dossier titoli Fineco", "Bonifico")
        m.extra["titolo"] = titolo
    elif t.startswith("utilizzo carta di credito"):
        m.escluso = "Saldo mensile della carta di credito: il dettaglio è nell'estratto della carta"
    elif t.startswith("pagamento bancomat"):
        m.descrizione = completa.upper()[:70]
        m.extra["bancomat"] = True          # compare anche nell'estratto della carta
    elif t.startswith("prelievo"):
        m.descrizione, m.categoria = "PRELIEVO", "Contanti"
        m.metodo, m.metodi_match = "Bancomat", ("Bancomat", "Carta Fineco")
        m.extra["prelievo"] = True
    elif t.startswith("bonifico") or t.startswith("giroconto"):
        benef = _beneficiario(completa)
        if benef and banche._e_titolare(benef):
            m.escluso = "Giroconto verso un tuo altro conto"
        elif regole.categoria_assicurativa(f"{benef or ''} {completa}"):
            m.descrizione = f"{(benef or 'BONIFICO').upper()} - PREMIO ASSICURATIVO"
            m.categoria = regole.categoria_assicurativa(f"{benef or ''} {completa}")
        elif regole.e_investimento(completa):
            m.descrizione, m.categoria = f"{(benef or 'BONIFICO').upper()} - INVESTIMENTO", "Investimenti"
        else:
            m.descrizione = (benef or "BONIFICO").upper()
    elif regole.categoria_rettifica(f"{tipo} {completa}", entrata=False):
        # tassa trattenuta su dividendi, cedole, interessi: riduce la rendita (non è una spesa)
        m.descrizione, m.categoria = f"{tipo} - {completa[:45]}".upper()[:70], "Rendite finanziarie"
    elif ("tobin" in t or "delega f24" in t or "delega i24" in t or "delega f23" in t or t.startswith("ritenuta")
          or "impost" in t or "bollo" in t or "pagamento bollettino" in t and "pa" in t.split()):
        m.descrizione = (tipo if ("f24" in t or "i24" in t) else f"{tipo} - {completa[:40]}").upper()
        m.categoria = "Tasse e imposte"
    elif regole.e_investimento(f"{tipo} {completa}"):
        m.descrizione, m.categoria = f"{tipo} - {completa[:45]}".upper(), "Investimenti"
    elif t.startswith("commiss") or t.startswith("canone"):
        m.descrizione, m.categoria = (completa or tipo).upper()[:70], "Commissioni bancarie"
    elif "assicurazione" in t or regole.categoria_assicurativa(f"{tipo} {completa}"):
        m.descrizione = f"{tipo} - {completa[:40]}".upper()
        m.categoria = regole.categoria_assicurativa(f"{tipo} {completa}") or "Assicurazioni"
    elif "sepa direct debit" in t:
        creditore = re.split(r"\s+Addeb", completa, maxsplit=1)[0]
        m.descrizione = re.sub(r"\s+(S\.a\.r\.l\.|et Cie|S\.C\.A).*$", "", creditore, flags=re.I).upper()[:60]
    else:
        m.descrizione = f"{tipo} - {completa[:45]}".upper()


def e_conto_mediobanca(file) -> bool:
    try:
        file.seek(0)
        prima = file.read(300)
        file.seek(0)
    except Exception:
        return False
    if isinstance(prima, bytes):
        prima = prima.decode("utf-8", "ignore")
    return prima.lstrip("﻿").startswith("Data contabile;Data valuta;Tipologia")


def leggi_conto_mediobanca(file) -> list[MovBanca]:
    file.seek(0)
    df = pd.read_csv(file, sep=";", dtype=str)
    out = []
    for _, r in df.dropna(subset=["Data contabile"]).iterrows():
        entrata = banche_num(r.get("Entrate"))
        uscita = banche_num(r.get("Uscite"))
        importo = uscita if uscita else -entrata        # > 0 uscita, < 0 entrata
        testo = re.sub(r"\s+", " ", str(r["Tipologia"])).strip()
        m = MovBanca(data=pd.to_datetime(r["Data contabile"], dayfirst=True).date(), testo=testo, importo=importo,
                     fonte="Conto Mediobanca", metodo="Conto Mediobanca",
                     metodi_match=("Conto Mediobanca", "Bonifico"))
        tl = re.sub(r"\s+", " ", testo.lower())
        if "fanzola marco" in tl and ("bonif" in tl or "girofondi" in tl or "giroconto" in tl):
            m.escluso = "Giroconto da/verso un tuo altro conto"
        elif tl.startswith("bancomat") or "prelievo" in tl:
            m.descrizione, m.categoria = "PRELIEVO", "Contanti"
            m.metodo, m.metodi_match = "Bancomat", ("Bancomat", "Conto Mediobanca")
        elif importo < 0 and tl.startswith("titoli") and not any(k in tl for k in ("cedol", "dividend", "proventi")):
            # entrate da titoli: vendite, rimborsi di fondi, scadenze o eventi sui certificati
            nome = testo.split(" - ", 1)[-1].strip()
            m.descrizione, m.categoria = f"RIMBORSO/VENDITA - {nome}".upper()[:70], "Disinvestimenti"
        elif importo > 0 and tl.startswith("titoli"):
            nome = testo.split(" - ", 1)[-1].strip()
            m.descrizione, m.categoria = f"ACQUISTO/SOTTOSCRIZIONE - {nome}".upper()[:70], "Investimenti"
        elif importo < 0 and regole.e_disinvestimento(testo):
            m.descrizione, m.categoria = testo.upper()[:70], "Disinvestimenti"
        elif importo < 0 and any(k in tl for k in ("cedol", "dividend", "proventi", "interess")):
            m.descrizione, m.categoria = testo.upper()[:70], "Rendite finanziarie"
        elif importo < 0 and "stipend" in tl:
            m.descrizione, m.categoria = testo.upper()[:70], "Stipendio"
        elif regole.e_investimento(testo):
            nome = testo.split(" - ")[-1].strip()
            m.descrizione, m.categoria = f"SOTTOSCRIZIONE - {nome}".upper()[:70], "Investimenti"
        elif regole.categoria_rettifica(testo, entrata=False):
            m.descrizione, m.categoria = testo.upper()[:70], "Rendite finanziarie"
        elif "impost" in tl or "bollo" in tl or "ritenuta" in tl or "f24" in tl or "tasse" in tl:
            m.descrizione, m.categoria = testo.upper()[:70], "Tasse e imposte"
        elif "commission" in tl or "canone" in tl or "spese" in tl or "costo" in tl:
            m.descrizione, m.categoria = testo.upper()[:70], "Commissioni bancarie"
        else:
            m.descrizione = testo.upper()[:70]
        out.append(m)
    return out


# --------------------------------------------------------------------------
# K&H (Ungheria): "számlatörténet" in Excel, uno per conto (EUR, HUF, conti titoli)
# --------------------------------------------------------------------------
def e_kh_movimenti(file) -> bool:
    try:
        file.seek(0)
        testa = pd.read_excel(file, nrows=2)
        file.seek(0)
    except Exception:
        return False
    return {"Könyvelés dátuma", "Összeg", "Típus"} <= {str(c).strip() for c in testa.columns}


def _in_euro(importo: float, valuta: str, giorno: date) -> tuple[float, str]:
    if valuta in ("EUR", "", None):
        return importo, ""
    from modules import _pat_patrimonio as patrimonio
    cambio = patrimonio.tasso_del_giorno(valuta, giorno)
    if not cambio:
        raise ValueError(f"cambio EUR/{valuta} non disponibile")
    return round(importo / cambio, 2), f" [{importo:,.0f} {valuta}]".replace(",", ".")


def leggi_kh_movimenti(file) -> list[MovBanca]:
    file.seek(0)
    df = pd.read_excel(file)
    df.columns = [str(c).strip() for c in df.columns]
    df = df[pd.to_datetime(df["Könyvelés dátuma"], errors="coerce").notna() & df["Összeg"].notna()]
    valuta_conto = df["Összeg devizaneme"].dropna().mode()
    valuta_conto = valuta_conto.iloc[0] if len(valuta_conto) else "EUR"
    out = []
    for _, r in df.iterrows():
        giorno = pd.to_datetime(r["Könyvelés dátuma"]).date()
        valuta = r["Összeg devizaneme"] if isinstance(r["Összeg devizaneme"], str) else valuta_conto
        imp_eur, nota_valuta = _in_euro(-float(r["Összeg"]), valuta, giorno)   # > 0 uscita
        tipo = str(r["Típus"]) if isinstance(r["Típus"], str) else "Pagamento con carta (in corso)"
        partner = re.sub(r"\s+", " ", str(r.get("Partner elnevezése") or "")).strip()
        partner = "" if partner == "nan" else partner
        nota = re.sub(r"\s+", " ", str(r.get("Közlemény") or "")).strip()
        nota = "" if nota == "nan" else nota
        tl = (tipo + " " + nota).lower()
        m = MovBanca(data=giorno, testo=f"{tipo} · {partner or nota[:50]}{nota_valuta}", importo=imp_eur,
                     fonte=f"Conto K&H {valuta_conto}", metodo="Bonifico", metodi_match=("Bonifico",))
        if valuta != "EUR":
            m.extra["tolleranza"] = 0.05        # l'importo in euro registrato a mano può usare un cambio diverso
        if partner and banche._e_titolare(partner) and "munkab" not in tl:
            m.escluso = "Movimento da/verso un tuo altro conto"
        elif "vásárlás" in tl or not isinstance(r["Típus"], str):                     # pagamento con carta
            m.descrizione = re.sub(r"\s{2,}", " ", partner).upper()[:70]
            m.metodo, m.metodi_match = "Carta K&H", ("Carta K&H",)
        elif "készpénz" in tl or "atm" in tl:
            m.descrizione, m.categoria = "PRELIEVO", "Contanti"
            m.metodo, m.metodi_match = "Bancomat", ("Bancomat", "Carta K&H")
        elif ("díj" in tl or "dij" in tl) and "visszatérítés" not in tl:
            m.descrizione, m.categoria = f"COMMISSIONI K&H - {tipo}".upper()[:70], "Commissioni bancarie"
        elif "saját" in tl or "átvezetés" in tl or "top-up" in tl:
            m.escluso = "Giroconto tra i tuoi conti K&H"
        elif "teljesült megbízás" in tl or " db " in f" {nota.lower()} ":                # ordine titoli eseguito
            nome = re.sub(r"^[\d.,]+\s*db\s*", "", nota)[:55]
            if m.importo > 0:
                m.descrizione, m.categoria = f"SOTTOSCRIZIONE - {nome}".upper(), "Investimenti"
            else:
                m.descrizione, m.categoria = f"VENDITA/RIMBORSO - {nome}".upper(), "Disinvestimenti"
        elif "munkab" in tl or "óvártej" in partner.lower() or "ovartej" in partner.lower():
            m.descrizione, m.categoria = f"{partner} - STIPENDIO".upper(), "Stipendio"
        elif "kamat" in tl:
            m.descrizione, m.categoria = "INTERESSI CONTO K&H", "Rendite finanziarie"
        elif "díj" in tl or "dij" in tl:
            if "visszatérítés" in tl:                     # rimborso del canone (si annulla con il canone)
                m.descrizione, m.categoria = "RIMBORSO CANONE K&H", "Rimborsi"
            else:
                m.descrizione, m.categoria = f"COMMISSIONI K&H - {tipo}".upper()[:70], "Commissioni bancarie"
        elif "visszatérítés" in tl:
            m.descrizione, m.categoria = f"RIMBORSO - {tipo}".upper()[:70], "Rimborsi"
        else:
            m.descrizione = (partner or f"{tipo} {nota[:40]}").upper()[:70]
        out.append(m)
    return out


# --------------------------------------------------------------------------
# Wise: "transaction-history.csv"
# --------------------------------------------------------------------------
def e_wise(file) -> bool:
    try:
        file.seek(0)
        prima = file.read(200)
        file.seek(0)
    except Exception:
        return False
    if isinstance(prima, bytes):
        prima = prima.decode("utf-8", "ignore")
    return "Identificativo del trasferimento" in prima or "TransferWise ID" in prima


def leggi_wise(file) -> list[MovBanca]:
    file.seek(0)
    df = pd.read_csv(file, dtype=str)
    out = []
    for _, r in df.iterrows():
        if str(r.get("Stato", "")).upper() not in ("COMPLETED", ""):
            continue
        importo = float(r.get("Importo di origine (dopo le commissioni)") or 0)
        commissione = float(r.get("Importo della commissione di origine") or 0) if str(
            r.get("Importo della commissione di origine") or "").strip() not in ("", "nan") else 0.0
        if not importo:
            continue
        giorno = pd.to_datetime(r["Creato il"]).date()
        uscita = str(r["Direzione"]).upper() == "OUT"
        valore = round(importo + commissione, 2) if uscita else -importo
        nome = str(r.get("Nome del destinatario") or "").strip() if uscita else str(r.get("Nome d'origine") or "")
        nome = "" if nome == "nan" else nome
        cat_wise = str(r.get("Categoria") or "")
        valuta_dest = str(r.get("Valuta di destinazione") or "EUR")
        estero = "" if valuta_dest in ("EUR", "nan") else \
            f" [{r.get('Importo di destinazione (dopo le commissioni)')} {valuta_dest}]"
        m = MovBanca(data=giorno, testo=f"{cat_wise} · {nome}{estero}", importo=valore, fonte="Wise",
                     metodo="Carta Wise", metodi_match=("Carta Wise",), descrizione=nome.upper()[:70])
        if not uscita and ("denaro aggiunto" in cat_wise.lower() or banche._e_titolare(nome)):
            m.escluso = "Ricarica di Wise da un tuo altro conto"
        elif uscita and banche._e_titolare(nome):
            m.escluso = "Trasferimento verso un tuo altro conto"
        elif cat_wise.lower() == "liquidità":
            m.descrizione, m.categoria = "PRELIEVO", "Contanti"
            m.metodi_match = ("Carta Wise", "Bancomat")
        elif not uscita:
            m.descrizione, m.categoria = (f"CASHBACK WISE" if "cashback" in str(r.get("Causale", "")).lower()
                                          else f"WISE - {nome}".upper()[:70]), "Rimborsi"
        out.append(m)
    return out


def banche_num(x) -> float:
    if x is None or (isinstance(x, float) and pd.isna(x)) or not str(x).strip():
        return 0.0
    return abs(float(str(x).strip().replace(".", "").replace(",", ".")))


def leggi_estratti(files) -> tuple[list[MovBanca], list[str]]:
    """Riconosce ogni file e ritorna i movimenti; secondo valore = nomi dei file non riconosciuti."""
    movimenti, ignoti = [], []
    for k_file, f in enumerate(files):
        n_prima = len(movimenti)
        try:
            if e_carta_fineco(f):
                movimenti += leggi_carta_fineco(f)
            elif banche.e_fineco_movimenti(f):
                movimenti += leggi_conto_fineco(f)
            elif e_conto_mediobanca(f):
                movimenti += leggi_conto_mediobanca(f)
            elif e_kh_movimenti(f):
                movimenti += leggi_kh_movimenti(f)
            elif e_wise(f):
                movimenti += leggi_wise(f)
            else:
                ignoti.append(f.name)
        except Exception as e:
            ignoti.append(f"{f.name} ({e})")
        for m in movimenti[n_prima:]:
            m.extra["_file"] = k_file
    # stessi movimenti presenti in più file (es. due export che si sovrappongono): di ogni operazione tengo
    # tante copie quante ne ha il file che ne contiene di più. Due operazioni uguali nello STESSO file
    # (es. due prelievi da 100 € allo stesso sportello, due ingressi da 30 €) sono entrambe vere.
    from collections import Counter
    per_file: dict = {}
    for m in movimenti:
        chiave = (m.fonte, m.data, round(m.importo, 2), m.testo)
        per_file.setdefault(chiave, Counter())[m.extra.get("_file")] += 1
    tenuti: Counter = Counter()
    unici = []
    for m in movimenti:
        chiave = (m.fonte, m.data, round(m.importo, 2), m.testo)
        if tenuti[chiave] < max(per_file[chiave].values()):
            tenuti[chiave] += 1
            unici.append(m)
    # i prelievi bancomat compaiono sia nella carta sia nel conto: ne tengo uno solo
    carta = [m for m in unici if m.fonte == "Carta Fineco"]
    prelievi_carta = [m for m in carta if m.categoria == "Contanti"]
    finali = []
    for m in unici:
        if m.extra.get("prelievo") and any(abs(p.importo - m.importo) < 0.01 and abs((p.data - m.data).days) <= 4
                                           for p in prelievi_carta):
            continue
        if m.extra.get("carta") and any(abs(p.importo - m.importo) < 0.01 and abs((p.data - m.data).days) <= 4
                                        for p in carta):
            continue    # stessa spesa già letta dall'estratto della carta
        if m.extra.get("bancomat") and any(abs(p.importo - m.importo) < 0.01 and abs((p.data - m.data).days) <= 4
                                           for p in carta):
            continue
        finali.append(m)
    _annulla_storni(finali)
    return finali, ignoti


def _annulla_storni(movimenti: list[MovBanca]) -> None:
    """Un addebito e il suo storno (stesso importo, segno opposto, stessa fonte, entro 40 giorni) si annullano."""
    # nel conto Fineco solo gli storni della carta: un abbuono o uno sconto sul canone non annulla la commissione,
    # sono due movimenti distinti (la commissione e la sua riduzione)
    negativi = [m for m in movimenti if m.importo < 0 and not m.escluso
                and (m.fonte != "Conto Fineco" or m.extra.get("carta"))]
    for n in negativi:
        for p in movimenti:
            if (p.importo > 0 and not p.escluso and p.fonte == n.fonte and abs(p.importo + n.importo) < 0.01
                    and p.extra.get("carta") == n.extra.get("carta")
                    and abs((p.data - n.data).days) <= 40):
                p.escluso = n.escluso = "Addebito e storno dello stesso importo: si annullano"
                break


# --------------------------------------------------------------------------
# Giroconti tra i tuoi conti: non contano nei totali, ma servono al confronto banca per banca
# --------------------------------------------------------------------------
_METODO_BANCA = (("Mediobanca", "Conto Mediobanca"), ("K&H", "Conto K&H"), ("Wise", "Carta Wise"),
                 ("Fineco", "Bonifico"))


def banca_di(fonte: str) -> str | None:
    """Istituto (come nel patrimonio) a cui appartiene un estratto."""
    f = str(fonte or "")
    for chiave, banca in (("Mediobanca", "Mediobanca Premier"), ("K&H", "K&H"), ("Wise", "Wise"),
                          ("Fineco", "Fineco")):
        if chiave in f:
            return banca
    return None


def e_giroconto(m: MovBanca) -> bool:
    """Trasferimento tra due banche diverse tue (non quelli interni alla stessa banca né il saldo della carta)."""
    if not (m.escluso and "altro conto" in m.escluso):
        return False
    # cambi valuta e trasferimenti tra due conti K&H (fiorini ↔ euro): restano nella stessa banca
    if "K&H" in m.fonte and re.search(r"ÁTVEZET|ATVEZET|SAJÁT SZÁMLÁK|SAJAT SZAMLAK", m.testo.upper()):
        return False
    return True


def giroconto_da_registrare(m: MovBanca) -> dict:
    metodo = next((v for k, v in _METODO_BANCA if k in m.fonte), m.metodo)
    verso = "uscita" if m.importo > 0 else "entrata"
    testo = re.sub(r"\s+", " ", m.testo).strip()
    return {"data": m.data, "descrizione": (f"GIROCONTO {'VERSO' if verso == 'uscita' else 'DA'} ALTRO CONTO - "
                                            f"{testo}").upper()[:80],
            "importo": abs(m.importo), "metodo": metodo, "categoria": "Giroconto", "verso": verso,
            "banca": banca_di(m.fonte)}


def giroconti(banca: list[MovBanca], app: pd.DataFrame) -> tuple[list[dict], int]:
    """-> (giroconti da registrare, quanti già presenti). Un giroconto è già presente se nell'app c'è un
    movimento di categoria Giroconto con lo stesso metodo, importo e verso entro 3 giorni."""
    reg = app[app["categoria"] == "Giroconto"] if "categoria" in app.columns else app.iloc[0:0]
    liberi = set(reg.index)
    nuovi, gia = [], 0
    for m in [x for x in banca if e_giroconto(x)]:
        g = giroconto_da_registrare(m)
        segno = 1 if g["verso"] == "uscita" else -1
        cand = [k for k in liberi if reg.at[k, "metodo"] == g["metodo"]
                and abs(reg.at[k, "importo"] - segno * g["importo"]) < 0.015
                and abs((reg.at[k, "data"].date() - g["data"]).days) <= 3]
        if cand:
            liberi.discard(cand[0])
            gia += 1
        else:
            nuovi.append(g)
    return nuovi, gia


# --------------------------------------------------------------------------
# Abbinamento con i movimenti dell'app
# --------------------------------------------------------------------------
def abbina(banca: list[MovBanca], app: pd.DataFrame) -> dict:
    """app: DataFrame con id, data (datetime), descrizione, importo, metodo, tipo.
    Ritorna dict con: abbinati, differenze, mancanti, solo_app, esclusi, periodo, metodi."""
    attivi = [m for m in banca if not m.escluso]
    esclusi = [m for m in banca if m.escluso]
    if not attivi:
        return {"abbinati": [], "differenze": [], "mancanti": [], "solo_app": app.iloc[0:0], "esclusi": esclusi,
                "periodo": None, "metodi": set()}
    inizio, fine = min(m.data for m in attivi), max(m.data for m in attivi)
    metodi = {x for m in attivi for x in m.metodi_match}
    a = app[app["categoria"] != "Giroconto"].copy() if "categoria" in app.columns else app.copy()
    a["giorno"] = a["data"].dt.date
    a = a[(a["giorno"] >= inizio - timedelta(days=TOLLERANZA_GIORNI)) &
          (a["giorno"] <= fine + timedelta(days=TOLLERANZA_GIORNI))]
    # entrate e disinvestimenti sono soldi che arrivano sul conto: segno negativo come negli estratti
    a["segno"] = [-1 if (t == "Entrata" or c == "Disinvestimenti") else 1 for t, c in zip(a["tipo"], a["categoria"])]
    a["netto"] = a["importo"] * a["segno"]
    liberi = set(a.index)
    abbinati, differenze, restanti = [], [], []

    def tipi_ammessi(m: MovBanca) -> set:
        """Un investimento si abbina solo a un investimento, una tassa a una tassa, ecc."""
        fissi = {"Investimenti": {"Investimento", "Assicurazione"}, "Disinvestimenti": {"Giroconto"},
                 "Tasse e imposte": {"Tasse"}, "Rendite finanziarie": {"Entrata", "Tasse"}, "Stipendio": {"Entrata"},
                 "Polizze vita e previdenza": {"Assicurazione", "Investimento"},
                 "Assicurazioni": {"Assicurazione", "Spesa corrente"}}
        if m.categoria in fissi:
            return fissi[m.categoria]
        if m.importo < 0:
            # denaro ricevuto: entrata, oppure riduzione di una spesa (sconti, rimborsi del fondo sanitario)
            return {"Entrata", "Giroconto", "Spesa corrente", "Tasse", "Assicurazione"}
        return {"Spesa corrente", "Tasse", "Assicurazione"}

    def migliore(m: MovBanca, tolleranza: float, giorni: int, stesso_metodo: bool = False):
        cand = a.loc[list(liberi)]
        cand = cand[cand["tipo"].isin(tipi_ammessi(m))]
        if stesso_metodo:
            cand = cand[cand["metodo"].isin(m.metodi_match)]
        cand = cand[(cand["netto"] - m.importo).abs() <= tolleranza]
        cand = cand[cand["giorno"].map(lambda d: abs((d - m.data).days) <= giorni)]
        if cand.empty:
            return None
        # a parità di data e importo vince lo stesso metodo del file (es. Conto Mediobanca prima di un
        # Bonifico generico) e poi la stessa categoria
        punteggio = (cand["giorno"].map(lambda d: abs((d - m.data).days))
                     + (~cand["metodo"].isin(m.metodi_match)) * 3
                     + (cand["metodo"] != m.metodo) * 0.5
                     + ((cand["categoria"] != m.categoria) * 0.3 if m.categoria else 0)
                     + (cand["netto"] - m.importo).abs())
        return punteggio.idxmin()

    # 1° giro: stesso importo e stesso metodo di pagamento, per TUTTI gli estratti. Solo dopo (2° giro) si
    # accetta un metodo diverso (spesa registrata con la carta sbagliata), entro 3 giorni: così un movimento
    # di una banca non «ruba» quello di un'altra banca con lo stesso importo negli stessi giorni.
    da_fare = sorted(attivi, key=lambda x: x.data)
    for giro in (1, 2):
        rimasti = []
        for m in da_fare:
            tolleranza = max(0.015, abs(m.importo) * m.extra.get("tolleranza", 0))
            k = migliore(m, tolleranza, TOLLERANZA_GIORNI if giro == 1 else 3, stesso_metodo=giro == 1)
            # importi convertiti da altra valuta: con la tolleranza più larga accetto solo lo stesso metodo
            if k is not None and tolleranza > 0.015 and abs(a.at[k, "netto"] - m.importo) > 0.015 \
                    and a.at[k, "metodo"] not in m.metodi_match:
                k = None
            if k is None:
                rimasti.append(m)
            else:
                liberi.discard(k)
                abbinati.append((m, a.loc[k]))
        da_fare = rimasti
    restanti = da_fare
    def in_valuta(m: MovBanca):
        """Spesa registrata a mano in un'altra valuta (convertita al cambio BCE): l'addebito effettivo in euro
        può differire di qualche punto per il cambio della banca e le commissioni."""
        if "valuta" not in a.columns or m.importo <= 0:
            return None
        cand = a.loc[list(liberi)]
        cand = cand[cand["valuta"].notna() & (cand["valuta"] != "EUR") & (cand["netto"] > 0)]
        cand = cand[cand["tipo"].isin(tipi_ammessi(m)) & cand["metodo"].isin(m.metodi_match)]
        cand = cand[(cand["netto"] - m.importo).abs() <= max(1.0, m.importo * 0.06)]
        cand = cand[cand["giorno"].map(lambda d: abs((d - m.data).days) <= 5)]
        if cand.empty:
            return None
        return (cand["giorno"].map(lambda d: abs((d - m.data).days)) + (cand["netto"] - m.importo).abs()).idxmin()

    mancanti = []
    for m in restanti:                                         # 2° giro: piccole differenze (cambi, commissioni)
        k = in_valuta(m)
        if k is None and m.importo > 10 and (m.categoria in (None, "Contanti")):
            k = migliore(m, max(0.6, m.importo * 0.03), 3)
            if k is not None and (a.at[k, "metodo"] not in m.metodi_match or a.at[k, "netto"] <= 0):
                k = None
        if k is None:
            mancanti.append(m)
        else:
            liberi.discard(k)
            differenze.append((m, a.loc[k]))
    # periodo coperto da ogni estratto, per metodo di pagamento
    coperture = {}
    for m in banca:
        for metodo in m.metodi_match:
            ini, fin = coperture.get((m.fonte, metodo), (m.data, m.data))
            coperture[(m.fonte, metodo)] = (min(ini, m.data), max(fin, m.data))

    # "Bonifico" e "Bancomat" sono metodi generici (li usi con più banche): li considero coperti solo dagli
    # estratti della banca principale, altrimenti un estratto K&H segnalerebbe tutti i bonifici Fineco
    principali = {"Conto Fineco", "Carta Fineco"}

    def coperto(k) -> bool:
        giorno, metodo = a.at[k, "giorno"], a.at[k, "metodo"]
        return any(met == metodo and ini <= giorno <= fin and (metodo not in ("Bonifico", "Bancomat")
                                                              or fonte in principali)
                   for (fonte, met), (ini, fin) in coperture.items())

    # le entrate dei conti si importano a parte: qui si controllano solo le uscite
    solo_app = a.loc[[k for k in liberi if a.at[k, "netto"] > 0 and a.at[k, "tipo"] != "Giroconto"
                      and coperto(k)]].sort_values("data")
    return {"abbinati": abbinati, "differenze": differenze, "mancanti": mancanti, "solo_app": solo_app,
            "esclusi": esclusi, "periodo": (min(m.data for m in banca), max(m.data for m in banca)),
            "metodi": metodi}
