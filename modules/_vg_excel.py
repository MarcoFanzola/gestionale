"""
Viaggi - lettura e scrittura dei file Excel:
- planner annuale (griglia 12 mesi x 31 giorni, un viaggio = celle unite nella colonna del mese);
- report spese di un viaggio (con o senza colonna in valuta estera);
- lettura di un vecchio file di spese da importare.
"""
from __future__ import annotations

import calendar
import io
import re
from datetime import date, datetime, timedelta

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

MESI = ["GENNAIO", "FEBBRAIO", "MARZO", "APRILE", "MAGGIO", "GIUGNO", "LUGLIO", "AGOSTO", "SETTEMBRE",
        "OTTOBRE", "NOVEMBRE", "DICEMBRE"]
GIORNI = ["Lu", "Ma", "Me", "Gi", "Ve", "Sa", "Do"]
SABATO, DOMENICA = "FFF8D5", "8BC57E"            # colori del tuo planner
COLORI = ["BDD7EE", "F8CBAD", "C6E0B4", "FFE699", "D9C3E9", "B4E5E0", "F4B6C2", "E2EFDA", "FCE4D6", "DDEBF7"]


def colore(i: int) -> str:
    return COLORI[i % len(COLORI)]


# --------------------------------------------------------------------------
# Planner: lettura
# --------------------------------------------------------------------------
def leggi_planner(contenuto: bytes, anno: int | None = None) -> tuple[int, list[dict]]:
    """Ritorna (anno, [{nome, inizio, fine}]) leggendo un planner nel formato a griglia."""
    wb = openpyxl.load_workbook(io.BytesIO(contenuto))
    ws = wb.active
    if anno is None:
        m = re.search(r"(20\d\d)", ws.title or "")
        anno = int(m.group(1)) if m else date.today().year
    # colonna del nome del mese -> numero del mese (le etichette dei giorni sono in quella colonna, gli eventi nella successiva)
    mesi = {}
    for c in range(1, ws.max_column + 1):
        v = str(ws.cell(1, c).value or "").strip().upper()
        if v in MESI:
            mesi[c] = MESI.index(v) + 1
    if len(mesi) < 12:
        raise ValueError("Non trovo i 12 mesi nella prima riga del foglio.")
    unite = {}
    for r in ws.merged_cells.ranges:
        unite[(r.min_row, r.min_col)] = r.max_row
    eventi = []
    for col_mese, mese in mesi.items():
        col = col_mese + 1
        giorni_mese = calendar.monthrange(anno, mese)[1]
        for riga in range(2, 2 + giorni_mese):
            v = ws.cell(riga, col).value
            if v is None or not str(v).strip():
                continue
            ultima = min(unite.get((riga, col), riga), 1 + giorni_mese)
            nome = re.sub(r"\s+", " ", str(v)).strip()
            eventi.append({"nome": nome, "inizio": date(anno, mese, riga - 1), "fine": date(anno, mese, ultima - 1)})
    eventi.sort(key=lambda e: e["inizio"])
    # un viaggio a cavallo di due mesi è scritto due volte: fine mese + inizio del mese dopo
    uniti: list[dict] = []
    for e in eventi:
        p = uniti[-1] if uniti else None
        if p and p["nome"].lower() == e["nome"].lower() and e["inizio"] == p["fine"] + timedelta(days=1):
            p["fine"] = e["fine"]
        else:
            uniti.append(dict(e))
    return anno, uniti


# --------------------------------------------------------------------------
# Planner: scrittura
# --------------------------------------------------------------------------
def scrivi_planner(anno: int, viaggi: list[dict]) -> bytes:
    """viaggi: [{id, nome, inizio(date), fine(date)}] -> file Excel con lo stesso impianto del tuo planner."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Planner {anno}"
    sottile = Side(style="thin", color="BFBFBF")
    bordo = Border(left=sottile, right=sottile, top=sottile, bottom=sottile)
    centro = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for m in range(1, 13):
        cg, ce = 2 * m, 2 * m + 1
        ws.cell(1, cg, MESI[m - 1]).font = Font(bold=True)
        ws.merge_cells(start_row=1, start_column=cg, end_row=1, end_column=ce)
        ws.cell(1, cg).alignment = centro
        ws.column_dimensions[get_column_letter(cg)].width = 6
        ws.column_dimensions[get_column_letter(ce)].width = 16
        for g in range(1, calendar.monthrange(anno, m)[1] + 1):
            d = date(anno, m, g)
            for c in (cg, ce):
                cella = ws.cell(g + 1, c)
                cella.border = bordo
                if d.weekday() >= 5:
                    cella.fill = PatternFill("solid", fgColor=SABATO if d.weekday() == 5 else DOMENICA)
            ws.cell(g + 1, cg, f"{g} {GIORNI[d.weekday()]}").alignment = Alignment(vertical="center")
    for r in range(2, 33):
        ws.row_dimensions[r].height = 22
    for i, v in enumerate(sorted(viaggi, key=lambda x: x["inizio"])):
        ini, fin = max(v["inizio"], date(anno, 1, 1)), min(v["fine"], date(anno, 12, 31))
        d = ini
        while d <= fin:                                   # un blocco per ogni mese toccato dal viaggio
            fine_mese = date(d.year, d.month, calendar.monthrange(d.year, d.month)[1])
            f = min(fin, fine_mese)
            col, r1, r2 = 2 * d.month + 1, d.day + 1, f.day + 1
            ws.cell(r1, col, v["nome"].upper())
            if r2 > r1:
                ws.merge_cells(start_row=r1, start_column=col, end_row=r2, end_column=col)
            for r in range(r1, r2 + 1):
                ws.cell(r, col).fill = PatternFill("solid", fgColor=v.get("colore") or colore(v.get("id", i)))
            c = ws.cell(r1, col)
            c.alignment, c.font = centro, Font(bold=True, size=9)
            d = f + timedelta(days=1)
    ws.freeze_panes = "B2"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# --------------------------------------------------------------------------
# Spese: lettura di un vecchio file
# --------------------------------------------------------------------------
def _num(x):
    if x is None or x == "":
        return None
    if isinstance(x, (int, float)):
        return float(x)
    s = str(x).replace("€", "").strip()
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def leggi_spese(contenuto: bytes) -> list[dict]:
    """Legge un file di spese (come Spese_Istanbul / Spese_Sifnos): riconosce le colonne dall'intestazione."""
    wb = openpyxl.load_workbook(io.BytesIO(contenuto), data_only=True)
    ws = wb.active
    intest, riga_int = None, None
    for r in range(1, min(ws.max_row, 15) + 1):
        vals = [str(c.value or "").strip().lower() for c in ws[r]]
        if "data" in vals and any(v.startswith("descrizione") for v in vals):
            intest, riga_int = vals, r
            break
    if not intest:
        raise ValueError("Non trovo l'intestazione (servono almeno le colonne «Data» e «Descrizione»).")

    def col(*nomi):
        for i, v in enumerate(intest):
            if any(v.startswith(n) for n in nomi):
                return i
        return None

    c_data, c_desc = col("data"), col("descrizione")
    c_eur = col("eur", "importo", "euro")
    c_met, c_note = col("pagamento", "metodo"), col("note")
    c_val = next((i for i, v in enumerate(intest) if re.fullmatch(r"[a-z]{3}", v) and v != "eur"), None)
    valuta = intest[c_val].upper() if c_val is not None else None
    out = []
    for row in ws.iter_rows(min_row=riga_int + 1, values_only=True):
        d = row[c_data] if c_data is not None and c_data < len(row) else None
        if isinstance(d, datetime):
            d = d.date()
        if not isinstance(d, date):
            continue
        eur = _num(row[c_eur]) if c_eur is not None else None
        if eur is None:
            continue
        iv = _num(row[c_val]) if c_val is not None else None
        out.append({"data": d, "descrizione": str(row[c_desc] or "").strip(), "importo": round(eur, 2),
                    "valuta": valuta if iv else None, "importo_valuta": iv,
                    "metodo": str(row[c_met] or "").strip() if c_met is not None else "",
                    "note": str(row[c_note] or "").strip() if c_note is not None else ""})
    return out


# --------------------------------------------------------------------------
# Spese: scrittura del report
# --------------------------------------------------------------------------
def scrivi_spese(titolo: str, righe: list[dict], riepilogo: list[tuple[str, float]] | None = None,
                 persone: int = 1) -> bytes:
    """righe: [{data, descrizione, importo, valuta, importo_valuta, metodo, note}] ordinate per data.
    Con spese in valuta estera usa il formato con colonne VALUTA / EUR / Cambio (come Spese_Istanbul),
    altrimenti il formato semplice Data / Descrizione / Importo / Metodo (come Spese_Sifnos)."""
    valute = sorted({r["valuta"] for r in righe if r.get("valuta") and r.get("importo_valuta")})
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Elenco spese"
    grassetto = Font(bold=True)
    sfondo = PatternFill("solid", fgColor="D9E1F2")
    euro = '#,##0.00 €'
    if valute:
        cols = ["Data", "Descrizione", *valute, "EUR", "Cambio", "Pagamento", "Note"]
        larg = [12, 46, *[12] * len(valute), 12, 10, 14, 40]
    else:
        cols = ["Data", "Descrizione", "Importo", "Metodo", "Note"]
        larg = [12, 46, 12, 14, 40]
    for i, (c, w) in enumerate(zip(cols, larg), start=2):
        cella = ws.cell(2, i, c)
        cella.font, cella.fill = grassetto, sfondo
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.column_dimensions["A"].width = 3
    r = 3
    c_eur = cols.index("EUR" if valute else "Importo") + 2
    for x in righe:
        ws.cell(r, 2, x["data"]).number_format = "DD/MM/YYYY"
        ws.cell(r, 3, x["descrizione"])
        ws.cell(r, c_eur, round(float(x["importo"]), 2)).number_format = euro
        if valute:
            if x.get("valuta") in valute and x.get("importo_valuta"):
                cv = cols.index(x["valuta"]) + 2
                ws.cell(r, cv, round(float(x["importo_valuta"]), 2)).number_format = "#,##0.00"
                lv, le = get_column_letter(cv), get_column_letter(c_eur)
                ws.cell(r, c_eur + 1, f"=IFERROR({lv}{r}/{le}{r},\"\")").number_format = "0.00"
            ws.cell(r, c_eur + 2, x.get("metodo") or "")
            ws.cell(r, c_eur + 3, x.get("note") or "")
        else:
            ws.cell(r, c_eur + 1, x.get("metodo") or "")
            ws.cell(r, c_eur + 2, x.get("note") or "")
        r += 1
    le = get_column_letter(c_eur)
    ws.cell(r + 1, c_eur - 1, "Totale:").font = grassetto
    tot = ws.cell(r + 1, c_eur, f"=SUM({le}3:{le}{r - 1})" if righe else 0)
    tot.font, tot.number_format = grassetto, euro
    if persone and persone > 1:
        ws.cell(r + 2, c_eur - 1, f"A persona ({persone}):").font = grassetto
        ws.cell(r + 2, c_eur, f"={le}{r + 1}/{persone}").number_format = euro
    ws.freeze_panes = "B3"
    ws.cell(1, 2, titolo).font = Font(bold=True, size=13)

    if riepilogo:
        w2 = wb.create_sheet("Riepilogo")
        w2.cell(1, 1, "Categoria").font = grassetto
        w2.cell(1, 2, "Importo").font = grassetto
        for i, (cat, imp) in enumerate(riepilogo, start=2):
            w2.cell(i, 1, cat)
            w2.cell(i, 2, round(imp, 2)).number_format = euro
        n = len(riepilogo) + 1
        w2.cell(n + 1, 1, "Totale").font = grassetto
        w2.cell(n + 1, 2, f"=SUM(B2:B{n})").number_format = euro
        w2.column_dimensions["A"].width = 24
        w2.column_dimensions["B"].width = 14
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
