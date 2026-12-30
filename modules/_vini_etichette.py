"""
Etichette dei vini: immagine della bottiglia/etichetta recuperata dal web.

- Ricerca su Vivino (foto ufficiali della bottiglia) e immagini su Bing, Yahoo, DuckDuckGo:
  se una fonte è bloccata si usano le altre; le mancanti si ricercano da sole in sottofondo.
- L'immagine scelta viene scaricata e salvata in etichette/ (percorso relativo all'app),
  così resta visibile anche offline.
- Un'etichetta vale per cantina + vino + annata (stessa etichetta per tutti i formati).
- Tabella vini_etichette: chiave, file, url di origine, pagina, titolo, data, esito, manuale.
- Scelta automatica: tiene solo foto di UNA bottiglia scontornata (sagoma alta e stretta col
  collo, su sfondo uniforme); scarta astucci, casse, primi piani dell'etichetta, foto ambientate.
  Le immagini scelte o caricate a mano (manuale = 1) non vengono mai toccate.
"""
from __future__ import annotations

import hashlib
import html
import io
import json
import re
import unicodedata
import urllib.parse
import urllib.request
from datetime import datetime

import numpy as np

import database as db

CARTELLA = db.DATA_DIR / "etichette"
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) "
      "Chrome/131.0.0.0 Safari/537.36")
TIMEOUT = 7
LATO_MAX = 700  # px: le immagini salvate vengono ridotte a questa dimensione


def init_schema(conn) -> None:
    conn.execute("""CREATE TABLE IF NOT EXISTS vini_etichette (
        chiave        TEXT PRIMARY KEY,      -- cantina|vino|annata normalizzati
        cantina TEXT, vino TEXT, annata TEXT,
        file          TEXT,                  -- nome file dentro etichette/ (NULL se non trovata)
        url           TEXT,                  -- immagine originale
        pagina        TEXT,                  -- pagina web da cui proviene
        titolo        TEXT,
        fonte         TEXT,                  -- 'Bing' | 'DuckDuckGo' | 'Caricata' | 'URL'
        aggiornato_il TEXT NOT NULL,
        esito         TEXT                   -- 'ok' | 'non trovata'
    )""")
    if "manuale" not in {r[1] for r in conn.execute("PRAGMA table_info(vini_etichette)")}:
        conn.execute("ALTER TABLE vini_etichette ADD COLUMN manuale INTEGER NOT NULL DEFAULT 0")


def _n(s) -> str:
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode().lower()
    return "".join(ch for ch in s if ch.isalnum())


def chiave(cantina, vino, annata) -> str:
    return f"{_n(cantina)}|{_n(vino)}|{_n(annata)}"


def query(cantina, vino, annata) -> str:
    anno = annata if annata and str(annata).strip().upper() not in ("S.A.", "SA", "NV") else ""
    return " ".join(x for x in (cantina, vino, anno, "bottiglia") if x)


def _get(url: str, accetta: str = "text/html") -> bytes:
    req = urllib.request.Request(url, headers={"User-Agent": UA, "Accept": accetta,
                                               "Accept-Language": "it-IT,it;q=0.9,en;q=0.8"})
    with urllib.request.urlopen(req, timeout=TIMEOUT) as r:
        return r.read(8_000_000)


# --------------------------------------------------------------------------
# Ricerca candidati: più fonti indipendenti, se una è bloccata si usano le altre
# --------------------------------------------------------------------------
PAROLE_GENERICHE = {"de", "di", "del", "della", "dei", "la", "le", "il", "lo", "e", "et", "the", "of", "and",
                    "brut", "champagne", "docg", "doc", "aoc", "igt", "igp", "aop", "vino", "wine", "rosso",
                    "bianco", "rose", "metodo", "classico", "nv", "sa", "bottiglia", "bottle", "magnum",
                    "grand", "cru", "premier", "vin", "dop", "superiore", "classic", "extra"}


def _parole(s) -> list[str]:
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode().lower()
    return [w for w in re.split(r"[^a-z0-9]+", s) if w and not w.isdigit()]


def _parse_bing(testo: str, n: int, fonte: str) -> list[dict]:
    out = []
    for m in re.finditer(r' m="(\{[^"]+)"', testo):
        try:
            j = json.loads(html.unescape(m.group(1)))
        except ValueError:
            continue
        if j.get("murl"):
            out.append({"url": j["murl"], "miniatura": j.get("turl") or j["murl"],
                        "pagina": j.get("purl", ""), "titolo": j.get("t", ""), "fonte": fonte})
        if len(out) >= n:
            break
    return out


def _cerca_bing_async(q: str, n: int) -> list[dict]:
    url = "https://www.bing.com/images/async?" + urllib.parse.urlencode(
        {"q": q, "first": "0", "count": "35", "mmasync": "1", "setlang": "it"})
    return _parse_bing(_get(url).decode("utf-8", "ignore"), n, "Bing")


def _cerca_bing(q: str, n: int) -> list[dict]:
    url = "https://www.bing.com/images/search?" + urllib.parse.urlencode(
        {"q": q, "form": "HDRSC2", "first": "1", "setlang": "it"})
    return _parse_bing(_get(url).decode("utf-8", "ignore"), n, "Bing")


def _cerca_yahoo(q: str, n: int) -> list[dict]:
    testo = _get("https://images.search.yahoo.com/search/images?" + urllib.parse.urlencode({"p": q})
                 ).decode("utf-8", "ignore")
    out = []
    for blocco in re.findall(r"<li[^>]*id=\"resitem-\d+\".*?</li>", testo, re.S):
        img = re.search(r'data-origurl="([^"]+)"', blocco)
        if not img:
            continue
        pag = re.search(r'data-referenceurl="([^"]+)"', blocco)
        mini = re.search(r'<img[^>]+src="([^"]+)"', blocco)
        tit = re.search(r'tile-title[^"]*"[^>]*>([^<]*)<', blocco)
        out.append({"url": html.unescape(img.group(1)),
                    "miniatura": html.unescape(mini.group(1)) if mini else html.unescape(img.group(1)),
                    "pagina": html.unescape(pag.group(1)) if pag else "",
                    "titolo": html.unescape(tit.group(1)) if tit else "", "fonte": "Yahoo"})
        if len(out) >= n:
            break
    return out


def _cerca_ddg(q: str, n: int) -> list[dict]:
    pagina = _get("https://duckduckgo.com/?" + urllib.parse.urlencode({"q": q, "iax": "images", "ia": "images"}))
    m = re.search(rb'vqd=["\']?([\d-]+)', pagina)
    if not m:
        return []
    url = "https://duckduckgo.com/i.js?" + urllib.parse.urlencode(
        {"l": "it-it", "o": "json", "q": q, "vqd": m.group(1).decode(), "f": ",,,", "p": "1"})
    dati = json.loads(_get(url, "application/json"))
    return [{"url": r["image"], "miniatura": r.get("thumbnail") or r["image"], "pagina": r.get("url", ""),
             "titolo": r.get("title", ""), "fonte": "DuckDuckGo"} for r in dati.get("results", [])[:n]]


def _cerca_vivino(cantina, vino, annata, n: int = 6) -> list[dict]:
    """Vivino: foto ufficiali della sola bottiglia (sfondo trasparente). Tiene solo i vini il cui nome
    corrisponde davvero a cantina + vino, il più simile per primo."""
    q = f"{cantina} {vino}"
    testo = _get("https://www.vivino.com/search/wines?" + urllib.parse.urlencode({"q": q})).decode("utf-8", "ignore")
    m = re.search(r'data-ssr-props="([^"]*initialExploreResults[^"]*)"', testo)
    if not m:
        raise RuntimeError("pagina Vivino senza risultati leggibili")
    dati = json.loads(html.unescape(m.group(1)))
    matches = (dati.get("initialExploreResults") or {}).get("matches") or []
    cerca = [w for w in _parole(q) if w not in PAROLE_GENERICHE]
    obblig = [w for w in _parole(cantina) if w not in PAROLE_GENERICHE] or _parole(cantina)
    anno = str(annata or "").strip()
    out = []
    for x in matches:
        v = x.get("vintage") or {}
        img = ((v.get("image") or {}).get("variations") or {})
        grande = img.get("bottle_large") or img.get("bottle_medium")
        if not grande:
            continue
        nome = v.get("name", "")
        parole = set(_parole(nome))
        if not all(w in parole for w in obblig):
            continue
        trovate = sum(w in parole for w in cerca) / max(1, len(cerca))
        if trovate < 0.6:
            continue
        extra = len([w for w in parole if w not in PAROLE_GENERICHE and w not in cerca])
        punti = trovate - 0.15 * extra + (0.1 if anno and str(v.get("year")) == anno else 0)
        wine = v.get("wine") or {}
        pagina = (f"https://www.vivino.com/w/{wine['id']}" if wine.get("id")
                  else "https://www.vivino.com/search/wines?" + urllib.parse.urlencode({"q": q}))
        def assoluto(u):
            return "https:" + u if u.startswith("//") else u
        out.append((punti, {"url": assoluto(grande), "miniatura": assoluto(img.get("bottle_medium") or grande),
                            "pagina": pagina, "titolo": nome, "fonte": "Vivino"}))
    out.sort(key=lambda t: -t[0])
    viste, ris = set(), []
    for _, c in out:
        if c["url"] not in viste:
            viste.add(c["url"])
            ris.append(c)
    return ris[:n]


MOTORI = (("Bing", _cerca_bing_async), ("Bing (classico)", _cerca_bing), ("Yahoo", _cerca_yahoo),
          ("DuckDuckGo", _cerca_ddg))


def _annota_fonte(nome: str, n: int | None, errore: str | None = None) -> None:
    """Ricorda l'ultimo esito di ogni fonte (visibile nella sezione Etichette)."""
    try:
        stato = json.loads(db.leggi_valore("SELECT valore FROM app_meta WHERE chiave='etichette_fonti'") or "{}")
        stato[nome] = {"quando": datetime.now().isoformat(timespec="minutes"),
                       "esito": "ok" if errore is None else "errore",
                       "risultati": n, "errore": (errore or "")[:160]}
        db.esegui("INSERT OR REPLACE INTO app_meta (chiave, valore) VALUES ('etichette_fonti', ?)",
                  (json.dumps(stato),))
    except Exception:
        pass


def stato_fonti() -> dict:
    try:
        return json.loads(db.leggi_valore("SELECT valore FROM app_meta WHERE chiave='etichette_fonti'") or "{}")
    except Exception:
        return {}


def _prova(nome: str, funzione, *args) -> tuple[list[dict], str | None]:
    try:
        ris = funzione(*args)
        _annota_fonte(nome, len(ris))
        return ris, None
    except Exception as e:
        _annota_fonte(nome, None, str(e))
        return [], f"{nome}: {e}"


def _unisci(liste: list[list[dict]], n: int) -> list[dict]:
    """Alterna i risultati delle fonti (il migliore di ciascuna per primo), senza doppioni."""
    out, viste = [], set()
    for i in range(max((len(x) for x in liste), default=0)):
        for x in liste:
            if i < len(x) and x[i]["url"] not in viste:
                viste.add(x[i]["url"])
                out.append(x[i])
    return out[:n]


def cerca_candidati(cantina, vino, annata, n: int = 8, testo: str | None = None) -> list[dict]:
    """Candidati per la scelta manuale: prima Vivino, poi i motori di ricerca immagini che rispondono."""
    q = testo or query(cantina, vino, annata)
    errori, liste = [], []
    viv, err = _prova("Vivino", _cerca_vivino, cantina, vino, annata, 4)
    liste.append(viv)
    if err:
        errori.append(err)
    trovati = 0
    for nome, funzione in MOTORI:
        if nome == "Bing (classico)" and any(c.get("fonte") == "Bing" for x in liste for c in x):
            continue
        ris, err = _prova(nome, funzione, q, n)
        if err:
            errori.append(err)
        if ris:
            liste.append(ris)
            trovati += 1
            if trovati >= 2:   # bastano due motori che rispondono
                break
    out = _unisci(liste, n + len(viv))
    if not out and errori and len(errori) >= 1 + len(MOTORI):
        raise RuntimeError("; ".join(errori))
    return out


# --------------------------------------------------------------------------
# Riconoscimento: è la foto di una bottiglia singola?
# --------------------------------------------------------------------------
PAROLE_ESCLUSE = ("astuccio", "cassa", "cassetta", "cofanetto", "coffret", "kiste", "holzkiste", "gift",
                  "box", "confezione regalo", "owc", "case of", "lotto", " asta ", "catawiki", "auction",
                  "6 bottiglie", "3 bottiglie", "12 bottiglie", "x6", "x 6", "magazine",
                  "degustazione", "tasting", "calice", "glass")


def titolo_escluso(titolo: str) -> bool:
    t = f" {(titolo or '').lower()} "
    return any(p in t for p in PAROLE_ESCLUSE)


def analizza(img) -> tuple[bool, str, tuple | None]:
    """(ok, motivo, riquadro) - ok se l'immagine mostra una sola bottiglia scontornata.
    riquadro = (x0, y0, x1, y1) della bottiglia in proporzione 0..1, per ritagliarla."""
    if img.mode == "P" and "transparency" in img.info:
        img = img.convert("RGBA")
    if img.mode in ("RGBA", "LA"):
        alfa = img.getchannel("A").copy()
        alfa.thumbnail((320, 320))
        m = np.asarray(alfa) > 40
        if (~m).mean() > 0.2:   # sfondo trasparente: la sagoma è già ritagliata
            return _forma(m)
    im = img.convert("RGB")
    im.thumbnail((320, 320))
    a = np.asarray(im).astype(np.int16)
    h, w, _ = a.shape
    # sfondo stimato sui due lati (una bottiglia fotografata "a filo" tocca il bordo in alto e in basso)
    bordo = np.concatenate([a[:, :4].reshape(-1, 3), a[:, -4:].reshape(-1, 3)])
    sfondo = np.median(bordo, axis=0)
    unif = (np.abs(bordo - sfondo).sum(1) < 45).mean()
    if unif < 0.85:
        # foto già ritagliata a filo: proporzioni da bottiglia e angoli in alto "vuoti" ai lati del collo
        if 2.2 <= h / w <= 6.5:
            hh, ww = max(3, int(h * .14)), max(3, int(w * .22))
            sx, dx = a[:hh, :ww].reshape(-1, 3), a[:hh, -ww:].reshape(-1, 3)

            def piatto(z):
                return (np.abs(z - np.median(z, axis=0)).sum(1) < 45).mean() > 0.9
            if piatto(sx) and piatto(dx) and np.abs(np.median(sx, 0) - np.median(dx, 0)).sum() < 60:
                return True, "bottiglia ritagliata a filo", None
        return False, "sfondo non uniforme (foto ambientata o primo piano)", None
    return _forma(np.abs(a - sfondo).sum(2) > 60)


def _forma(mask) -> tuple[bool, str, tuple | None]:
    """Controlla che la sagoma (pixel diversi dallo sfondo) sia quella di una bottiglia singola."""
    h, w = mask.shape
    righe, col = mask.sum(1), mask.sum(0)
    rr = np.where(righe > max(2, 0.01 * w))[0]
    cc = np.where(col > max(2, 0.01 * h))[0]
    if len(rr) < 10 or len(cc) < 5:
        return False, "immagine vuota", None
    y0, y1, x0, x1 = rr[0], rr[-1], cc[0], cc[-1]
    bh, bw = y1 - y0 + 1, x1 - x0 + 1
    if bh < 0.45 * h:
        return False, "soggetto troppo piccolo", None
    if not 2.2 <= bh / bw <= 6.5:
        return False, "proporzioni non da bottiglia (astuccio, cassa o più bottiglie)", None
    larg = righe[y0:y1 + 1]
    collo = np.median(larg[int(bh * .04):int(bh * .22)])
    corpo = np.median(larg[int(bh * .55):int(bh * .9)])
    if corpo <= 0 or collo / corpo > 0.62:
        return False, "sagoma senza collo (astuccio o scatola)", None
    riempimento = (mask[y0 + int(bh * .6):y0 + int(bh * .85), x0:x1 + 1].sum(1) / bw).mean()
    if riempimento < 0.6:
        return False, "più oggetti affiancati", None
    return True, "bottiglia", (x0 / w, y0 / h, (x1 + 1) / w, (y1 + 1) / h)


# --------------------------------------------------------------------------
# Download e salvataggio
# --------------------------------------------------------------------------
def _salva_immagine(dati: bytes, k: str, verifica: bool = False) -> str:
    """Salva l'immagine; con verifica=True accetta solo una bottiglia singola e la ritaglia."""
    from PIL import Image

    img = Image.open(io.BytesIO(dati))
    img.load()
    if img.width < 80 or img.height < 80:
        raise ValueError("immagine troppo piccola")
    if verifica:
        ok, motivo, riq = analizza(img)
        if not ok:
            raise ValueError(motivo)
        if riq:  # ritaglio attorno alla bottiglia con un piccolo margine
            x0, y0, x1, y1 = riq
            mx, my = (x1 - x0) * 0.12, (y1 - y0) * 0.03
            img = img.crop((max(0, (x0 - mx) * img.width), max(0, (y0 - my) * img.height),
                            min(img.width, (x1 + mx) * img.width), min(img.height, (y1 + my) * img.height)))
    if img.mode in ("RGBA", "LA", "P"):
        img = img.convert("RGBA")
        fondo = Image.new("RGB", img.size, (255, 255, 255))
        fondo.paste(img, mask=img.split()[-1])
        img = fondo
    else:
        img = img.convert("RGB")
    img.thumbnail((LATO_MAX, LATO_MAX))
    CARTELLA.mkdir(exist_ok=True)
    nome = hashlib.sha1(k.encode()).hexdigest()[:16] + ".jpg"
    img.save(CARTELLA / nome, "JPEG", quality=88)
    return nome


def _registra(cantina, vino, annata, file, url, pagina, titolo, fonte, esito, manuale: bool = False) -> None:
    db.esegui("""INSERT INTO vini_etichette (chiave, cantina, vino, annata, file, url, pagina, titolo, fonte,
                     aggiornato_il, esito, manuale) VALUES (?,?,?,?,?,?,?,?,?,?,?,?)
                 ON CONFLICT(chiave) DO UPDATE SET file=excluded.file, url=excluded.url, pagina=excluded.pagina,
                     titolo=excluded.titolo, fonte=excluded.fonte, aggiornato_il=excluded.aggiornato_il,
                     esito=excluded.esito, cantina=excluded.cantina, vino=excluded.vino, annata=excluded.annata,
                     manuale=excluded.manuale""",
              (chiave(cantina, vino, annata), cantina, vino, annata, file, url, pagina, titolo, fonte,
               datetime.now().isoformat(timespec="seconds"), esito, int(manuale)))


def usa_candidato(cantina, vino, annata, cand: dict, automatica: bool = False) -> None:
    """Scarica l'immagine del candidato (o la sua miniatura, se l'originale non si scarica).
    automatica=True: accetta solo una bottiglia singola (scelta dell'app, non dell'utente)."""
    k = chiave(cantina, vino, annata)
    ultimo = None
    for url in (cand["url"], cand.get("miniatura")):
        if not url:
            continue
        try:
            nome = _salva_immagine(_get(url, "image/*"), k, verifica=automatica)
            _registra(cantina, vino, annata, nome, url, cand.get("pagina"), cand.get("titolo"),
                      cand.get("fonte"), "ok", manuale=not automatica)
            return
        except Exception as e:
            ultimo = e
    raise RuntimeError(f"Immagine non scaricabile ({ultimo})")


def salva_caricata(cantina, vino, annata, dati: bytes) -> None:
    nome = _salva_immagine(dati, chiave(cantina, vino, annata))
    _registra(cantina, vino, annata, nome, None, None, "Foto caricata", "Caricata", "ok", manuale=True)


def da_url(cantina, vino, annata, url: str) -> None:
    usa_candidato(cantina, vino, annata, {"url": url.strip(), "fonte": "URL", "titolo": "Indirizzo inserito"})


def _query_alternative(cantina, vino, annata) -> list[str]:
    anno = annata if annata and str(annata).strip().upper() not in ("S.A.", "SA", "NV") else ""
    base = " ".join(x for x in (cantina, vino, anno) if x)
    return [query(cantina, vino, annata), base + " bottle"]


ATTESA_ERRORE_H = 2      # dopo un problema di rete riprova dopo 2 ore
ATTESA_NON_TROVATA_G = 3  # se non trovata riprova dopo 3 giorni (le fonti cambiano)


def da_riprovare(info: dict | None) -> bool:
    """True se conviene (ri)cercare l'etichetta in automatico."""
    if info is None:
        return True
    if info.get("file") or info.get("manuale"):
        return False
    try:
        eta = datetime.now() - datetime.fromisoformat(info["aggiornato_il"])
    except (TypeError, ValueError, KeyError):
        return True
    if info.get("esito") == "errore rete":
        return eta.total_seconds() > ATTESA_ERRORE_H * 3600
    return eta.days >= ATTESA_NON_TROVATA_G


def _pertinente(c: dict, cantina) -> bool:
    """Per la scelta 'di riserva': il nome della cantina compare nel titolo o nella pagina."""
    testo = " ".join(_parole(f"{c.get('titolo')} {c.get('pagina')} {c.get('url')}"))
    obblig = [w for w in _parole(cantina) if w not in PAROLE_GENERICHE] or _parole(cantina)
    return bool(obblig) and all(w in testo for w in obblig)


def recupera_automatica(cantina, vino, annata, limite_s: int = 75) -> bool:
    """Ricerca automatica dell'etichetta, senza intervento:
    1) Vivino: foto ufficiale della sola bottiglia del vino corrispondente;
    2) motori di ricerca immagini (Bing, Yahoo, DuckDuckGo: si usano quelli che rispondono),
       tenendo il primo risultato che è davvero la foto di UNA bottiglia;
    3) se nessuna foto supera il controllo, la prima immagine pertinente (si potrà ricontrollare).
    Se nessuna fonte risponde registra 'errore rete' e riprova da sola più tardi."""
    import time
    from PIL import Image
    fine = time.monotonic() + limite_s
    candidati, viste, risposte = [], set(), 0

    def aggiungi(lista):
        for c in lista:
            if c["url"] not in viste and not titolo_escluso(c.get("titolo")):
                viste.add(c["url"])
                candidati.append(c)

    viv, err = _prova("Vivino", _cerca_vivino, cantina, vino, annata, 4)
    risposte += err is None
    aggiungi(viv)
    for c in viv:   # foto ufficiali: basta che si scarichino e siano una bottiglia
        try:
            usa_candidato(cantina, vino, annata, c, automatica=True)
            return True
        except Exception:
            continue

    provati = 0
    for q in _query_alternative(cantina, vino, annata):
        for nome, funzione in MOTORI:
            if time.monotonic() > fine:
                break
            ris, err = _prova(nome, funzione, q, 15)
            if err is None:
                risposte += 1
            nuovi = [c for c in ris if c["url"] not in viste and not titolo_escluso(c.get("titolo"))]
            aggiungi(ris)
            for c in nuovi:
                if time.monotonic() > fine or provati >= 25:
                    break
                provati += 1
                try:  # prima la miniatura (veloce) per scartare subito le immagini sbagliate
                    if c.get("miniatura") and c["miniatura"] != c["url"]:
                        if not analizza(Image.open(io.BytesIO(_get(c["miniatura"], "image/*"))))[0]:
                            continue
                    usa_candidato(cantina, vino, annata, c, automatica=True)
                    return True
                except Exception:
                    continue
            if ris:
                break   # questo motore ha risposto: non serve interrogare gli altri per la stessa ricerca

    # riserva: la prima immagine pertinente, anche se non è scontornata
    for c in [x for x in candidati if _pertinente(x, cantina)][:6]:
        if time.monotonic() > fine + 20:
            break
        try:
            usa_candidato(cantina, vino, annata, c, automatica=False)
            db.esegui("UPDATE vini_etichette SET manuale=0, esito='ok (da verificare)' WHERE chiave=?",
                      (chiave(cantina, vino, annata),))
            return True
        except Exception:
            continue

    vecchia = leggi(cantina, vino, annata)
    if vecchia and vecchia.get("file"):
        return False   # c'era già un'immagine: la lascio
    _registra(cantina, vino, annata, None, None, None, None, None,
              "non trovata" if risposte else "errore rete")
    return False


def mancanti_da_cercare() -> list[dict]:
    """Vini in cantina o consumati senza etichetta, per cui è ora di (ri)provare la ricerca."""
    reg = tutte()
    out = []
    for v in db.leggi("SELECT DISTINCT cantina, vino, annata FROM vini_bottiglie"):
        if da_riprovare(reg.get(chiave(v["cantina"], v["vino"], v["annata"]))):
            out.append(v)
    return out


_lavoro_attivo = False


def recupero_in_sottofondo() -> bool:
    """Cerca in sottofondo le etichette mancanti (al massimo una volta ogni 30 minuti).
    -> True se una ricerca è in corso."""
    global _lavoro_attivo
    if _lavoro_attivo:
        return True
    ultimo = db.leggi_valore("SELECT valore FROM app_meta WHERE chiave='etichette_auto_ultimo'")
    try:
        if ultimo and (datetime.now() - datetime.fromisoformat(ultimo)).total_seconds() < 1800:
            return False
    except ValueError:
        pass
    da_fare = mancanti_da_cercare()
    db.esegui("INSERT OR REPLACE INTO app_meta (chiave, valore) VALUES ('etichette_auto_ultimo', ?)",
              (datetime.now().isoformat(timespec="seconds"),))
    if not da_fare:
        return False

    def lavoro():
        global _lavoro_attivo
        try:
            for v in da_fare[:15]:
                try:
                    recupera_automatica(v["cantina"], v["vino"], v["annata"])
                except Exception:
                    pass
        finally:
            _lavoro_attivo = False
    import threading
    _lavoro_attivo = True
    threading.Thread(target=lavoro, daemon=True).start()
    return True


def da_ricontrollare() -> list[dict]:
    """Etichette scelte in automatico che non superano il controllo 'bottiglia singola'."""
    from PIL import Image
    out = []
    for r in db.leggi("SELECT * FROM vini_etichette WHERE COALESCE(manuale,0)=0"):
        p = percorso(r)
        if p is None:
            continue
        try:
            ok, motivo, _ = analizza(Image.open(p))
        except Exception:
            ok, motivo = False, "immagine illeggibile"
        if not ok:
            out.append({**r, "motivo": motivo})
    return out


def rimuovi(cantina, vino, annata) -> None:
    info = leggi(cantina, vino, annata)
    if info and info.get("file"):
        try:
            (CARTELLA / info["file"]).unlink()
        except OSError:
            pass
    _registra(cantina, vino, annata, None, None, None, None, "Rimossa", "non trovata", manuale=True)


# --------------------------------------------------------------------------
# Lettura
# --------------------------------------------------------------------------
def leggi(cantina, vino, annata) -> dict | None:
    r = db.leggi("SELECT * FROM vini_etichette WHERE chiave=?", (chiave(cantina, vino, annata),))
    return r[0] if r else None


def percorso(info: dict | None):
    if info and info.get("file"):
        p = CARTELLA / info["file"]
        if p.exists():
            return p
    return None


def tutte() -> dict[str, dict]:
    return {r["chiave"]: r for r in db.leggi("SELECT * FROM vini_etichette")}
