"""
Etichette dei vini: immagine della bottiglia/etichetta recuperata dal web.

- Ricerca immagini su Bing (gratuita, senza chiave) e, in alternativa, DuckDuckGo.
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
TIMEOUT = 8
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
# Ricerca candidati
# --------------------------------------------------------------------------
def _cerca_bing(q: str, n: int) -> list[dict]:
    url = "https://www.bing.com/images/search?" + urllib.parse.urlencode(
        {"q": q, "form": "HDRSC2", "first": "1", "setlang": "it"})
    testo = _get(url).decode("utf-8", "ignore")
    out = []
    for m in re.finditer(r' m="([^"]+)"', testo):
        try:
            j = json.loads(html.unescape(m.group(1)))
        except ValueError:
            continue
        if j.get("murl"):
            out.append({"url": j["murl"], "miniatura": j.get("turl") or j["murl"],
                        "pagina": j.get("purl", ""), "titolo": j.get("t", ""), "fonte": "Bing"})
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


def cerca_candidati(cantina, vino, annata, n: int = 8, testo: str | None = None) -> list[dict]:
    q = testo or query(cantina, vino, annata)
    errori = []
    for funzione in (_cerca_bing, _cerca_ddg):
        try:
            ris = funzione(q, n)
            if ris:
                return ris
        except Exception as e:  # rete assente, sito cambiato…
            errori.append(f"{funzione.__name__}: {e}")
    if errori:
        raise RuntimeError("; ".join(errori))
    return []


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
    mask = np.abs(a - sfondo).sum(2) > 60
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
    return [query(cantina, vino, annata), base + " bottle", base]


def recupera_automatica(cantina, vino, annata) -> bool:
    """Ricerca automatica: prende il primo risultato che è davvero la foto di UNA bottiglia
    (niente astucci, casse, primi piani). Prova più ricerche; se nessuna va bene, nessuna etichetta."""
    visti, provati, rete_ok = set(), 0, False
    for q in _query_alternative(cantina, vino, annata):
        try:
            cand = cerca_candidati(cantina, vino, annata, n=15, testo=q)
            rete_ok = True
        except Exception:
            continue
        for c in cand:
            if c["url"] in visti or titolo_escluso(c.get("titolo")):
                continue
            visti.add(c["url"])
            provati += 1
            # prima la miniatura (veloce) per scartare subito le immagini sbagliate
            try:
                if c.get("miniatura") and c["miniatura"] != c["url"]:
                    from PIL import Image
                    if not analizza(Image.open(io.BytesIO(_get(c["miniatura"], "image/*"))))[0]:
                        continue
                usa_candidato(cantina, vino, annata, c, automatica=True)
                return True
            except Exception:
                continue
        if provati >= 30:
            break
    if not rete_ok:
        return False  # rete non disponibile: riproverà la prossima volta
    vecchia = leggi(cantina, vino, annata)
    if vecchia and vecchia.get("file"):
        try:
            (CARTELLA / vecchia["file"]).unlink()
        except OSError:
            pass
    _registra(cantina, vino, annata, None, None, None, None, None, "non trovata")
    return False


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
