"""
Salute - export del riepilogo delle analisi: PDF da stampare (A4 o A3 orizzontale, a pagina piena) ed Excel.
"""
from __future__ import annotations

import io
from datetime import date

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import A3, A4, landscape
from reportlab.lib.units import mm
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
from reportlab.lib.styles import ParagraphStyle

BLU = colors.HexColor("#1b2440")
ROSSO = colors.HexColor("#b3261e")
GRUPPO = colors.HexColor("#eef1f7")


def _data_breve(d: str) -> str:
    return date.fromisoformat(d).strftime("%d/%m/%y")


def pdf_riepilogo(righe: list[dict], date_sel: list[str], formato: str = "A4", titolo: str = "") -> bytes:
    """Prova caratteri via via più piccoli finché ogni blocco di date sta in una sola pagina (minimo 5,5 pt)."""
    pagina = landscape(A3 if formato == "A3" else A4)
    altezza = pagina[1] - 8 * mm - 10 * mm - 14 * mm
    corpo = max(5.5, min(9.0 if formato == "A3" else 8.0, altezza / (len(righe) + 1) - 2.6))
    while True:
        pdf, pagine, blocchi = _pdf(righe, date_sel, formato, titolo, corpo)
        if pagine <= blocchi or corpo <= 5.0:
            return pdf
        corpo = max(5.0, corpo - 0.3)


def _pdf(righe: list[dict], date_sel: list[str], formato: str, titolo: str, corpo: float):
    """righe: [{tipo:'gruppo'|'esame', nome, unita, valori:{data: (testo, fuori)}}]. Una tabella a tutta
    pagina: se le date non stanno in una pagina, continua su altre pagine ripetendo nomi ed unità."""
    pagina = landscape(A3 if formato == "A3" else A4)
    margine = 8 * mm
    larghezza = pagina[0] - 2 * margine
    font, grassetto = "Helvetica", "Helvetica-Bold"
    nomi = [r["nome"] for r in righe if r["tipo"] == "esame"] or ["Esame"]
    w_nome = min(max(stringWidth(n, font, corpo) for n in nomi) + 6, 62 * mm if formato == "A3" else 50 * mm)
    w_um = min(max([stringWidth(r.get("unita") or "", font, corpo) for r in righe] + [20]) + 6, 22 * mm)
    min_col = stringWidth("00/00/00", grassetto, corpo) + 5
    per_pagina = max(1, int((larghezza - w_nome - w_um) // min_col))
    blocchi = [date_sel[i:i + per_pagina] for i in range(0, len(date_sel), per_pagina)] or [[]]
    # blocchi equilibrati (es. 42 date su 2 pagine: 21 + 21, non 35 + 7)
    if len(blocchi) > 1:
        n = -(-len(date_sel) // len(blocchi))
        blocchi = [date_sel[i:i + n] for i in range(0, len(date_sel), n)]

    st_nome = ParagraphStyle("n", fontName=font, fontSize=corpo, leading=corpo + 1.0)
    st_gruppo = ParagraphStyle("g", fontName=grassetto, fontSize=corpo + .3, leading=corpo + 1.3, textColor=BLU)
    st_tit = ParagraphStyle("t", fontName=grassetto, fontSize=13 if formato == "A3" else 11, leading=16,
                            textColor=BLU)
    st_sotto = ParagraphStyle("s", fontName=font, fontSize=8, leading=10, textColor=colors.HexColor("#666666"))
    storia = []
    for i, blocco in enumerate(blocchi):
        w_data = (larghezza - w_nome - w_um) / max(len(blocco), 1)
        storia.append(Paragraph(titolo or "Riepilogo analisi del sangue", st_tit))
        sotto = f"Dal {_data_breve(blocco[0])} al {_data_breve(blocco[-1])}" if blocco else ""
        if len(blocchi) > 1:
            sotto += f" · parte {i + 1} di {len(blocchi)}"
        storia.append(Paragraph(sotto + f" · stampato il {date.today().strftime('%d/%m/%Y')} · "
                                "in rosso i valori fuori dai riferimenti", st_sotto))
        storia.append(Spacer(1, 3 * mm))
        dati = [["ANALISI", "U.M.", *[_data_breve(d) for d in blocco]]]
        stile = [("FONT", (0, 0), (-1, 0), grassetto, corpo), ("BACKGROUND", (0, 0), (-1, 0), BLU),
                 ("TEXTCOLOR", (0, 0), (-1, 0), colors.white), ("FONT", (0, 1), (-1, -1), font, corpo),
                 ("ALIGN", (2, 0), (-1, -1), "CENTER"), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                 ("GRID", (0, 0), (-1, -1), .25, colors.HexColor("#c8ccd6")),
                 ("TOPPADDING", (0, 0), (-1, -1), .7), ("BOTTOMPADDING", (0, 0), (-1, -1), .7),
                 ("LEFTPADDING", (0, 0), (-1, -1), 2), ("RIGHTPADDING", (0, 0), (-1, -1), 2)]
        for r in righe:
            y = len(dati)
            if r["tipo"] == "gruppo":
                dati.append([Paragraph(r["nome"].upper(), st_gruppo), "", *[""] * len(blocco)])
                stile += [("SPAN", (0, y), (-1, y)), ("BACKGROUND", (0, y), (-1, y), GRUPPO)]
                continue
            valori = []
            for k, d in enumerate(blocco):
                testo, fuori = r["valori"].get(d, ("", False))
                valori.append(testo)
                if fuori:
                    stile += [("TEXTCOLOR", (2 + k, y), (2 + k, y), ROSSO),
                              ("FONT", (2 + k, y), (2 + k, y), grassetto, corpo)]
            dati.append([Paragraph(r["nome"], st_nome), r.get("unita") or "", *valori])
            if y % 2 == 0:
                stile.append(("BACKGROUND", (0, y), (-1, y), colors.HexColor("#fafafa")))
        t = Table(dati, colWidths=[w_nome, w_um, *[w_data] * len(blocco)], repeatRows=1)
        t.setStyle(TableStyle(stile))
        storia.append(t)
        if i < len(blocchi) - 1:
            storia.append(PageBreak())

    buf = io.BytesIO()

    def piede(canvas, doc):
        canvas.saveState()
        canvas.setFont(font, 7)
        canvas.setFillColor(colors.HexColor("#888888"))
        canvas.drawRightString(pagina[0] - margine, 5 * mm, f"Pagina {doc.page}")
        canvas.restoreState()

    doc = SimpleDocTemplate(buf, pagesize=pagina, leftMargin=margine, rightMargin=margine, topMargin=margine,
                            bottomMargin=10 * mm, title=titolo or "Riepilogo analisi")
    doc.build(storia, onFirstPage=piede, onLaterPages=piede)
    return buf.getvalue(), doc.page, len(blocchi)


def excel_riepilogo(righe: list[dict], date_sel: list[str]) -> bytes:
    """Stesso impianto del tuo file: righe = esami, colonne = date, intestazioni bloccate."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Esami"
    sottile = Side(style="thin", color="C8CCD6")
    bordo = Border(left=sottile, right=sottile, top=sottile, bottom=sottile)
    ws.cell(1, 1, "ANALISI").font = Font(bold=True, color="FFFFFF")
    ws.cell(1, 2, "U.M.").font = Font(bold=True, color="FFFFFF")
    for j, d in enumerate(date_sel, start=3):
        c = ws.cell(1, j, date.fromisoformat(d))
        c.number_format, c.font = "dd/mm/yy", Font(bold=True, color="FFFFFF")
        c.alignment = Alignment(horizontal="center")
        ws.column_dimensions[get_column_letter(j)].width = 9.5
    for j in range(1, len(date_sel) + 3):
        ws.cell(1, j).fill = PatternFill("solid", fgColor="1B2440")
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 13
    r_excel = 2
    for r in righe:
        if r["tipo"] == "gruppo":
            c = ws.cell(r_excel, 1, r["nome"].upper())
            c.font = Font(bold=True, color="1B2440")
            for j in range(1, len(date_sel) + 3):
                ws.cell(r_excel, j).fill = PatternFill("solid", fgColor="EEF1F7")
            r_excel += 1
            continue
        ws.cell(r_excel, 1, r["nome"]).border = bordo
        ws.cell(r_excel, 2, r.get("unita") or "").border = bordo
        for j, d in enumerate(date_sel, start=3):
            testo, fuori = r["valori"].get(d, ("", False))
            try:
                v = float(testo.replace(",", ".")) if testo else None
            except ValueError:
                v = testo
            c = ws.cell(r_excel, j, v)
            c.border, c.alignment = bordo, Alignment(horizontal="center")
            if fuori:
                c.font = Font(bold=True, color="B3261E")
        r_excel += 1
    ws.freeze_panes = "C2"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
