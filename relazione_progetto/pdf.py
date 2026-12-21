"""Generazione PDF della relazione tecnica di progetto (ReportLab)."""
from __future__ import annotations

from io import BytesIO
from typing import Any, Dict, List, Optional
from xml.sax.saxutils import escape

from reportlab.lib import colors
from reportlab.lib.enums import TA_JUSTIFY
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas
from reportlab.platypus import (
    BaseDocTemplate, Frame, Image, KeepTogether, NextPageTemplate, PageBreak, PageTemplate,
    Paragraph, Spacer, Table, TableStyle,
)

BLU = colors.HexColor("#1F3A5F")
GRIGIO = colors.HexColor("#F2F4F7")
ROSSO = colors.HexColor("#B42318")
VERDE = colors.HexColor("#067647")


def _p(text: Any, style) -> Paragraph:
    return Paragraph(escape(str(text if text is not None else "")).replace("\n", "<br/>"), style)


class _NumberedCanvas(canvas.Canvas):
    """Canvas con numerazione 'Pagina X di Y' (esclusa la copertina)."""

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self._states: List[dict] = []

    def showPage(self):
        self._states.append(dict(self.__dict__))
        self._startPage()

    def save(self):
        n = len(self._states)
        for st in self._states:
            self.__dict__.update(st)
            if self._pageNumber > 1:
                self.saveState()
                self.setFont("Helvetica", 8)
                self.setFillColor(colors.grey)
                w = self._pagesize[0]
                self.drawRightString(w - 15 * mm, 8 * mm, f"Pagina {self._pageNumber} di {n}")
                self.restoreState()
            canvas.Canvas.showPage(self)
        canvas.Canvas.save(self)


def _styles():
    ss = getSampleStyleSheet()
    body = ParagraphStyle("body", parent=ss["BodyText"], fontName="Helvetica", fontSize=9.5, leading=13, alignment=TA_JUSTIFY, spaceAfter=4)
    return {
        "body": body,
        "bullet": ParagraphStyle("bullet", parent=body, leftIndent=8, firstLineIndent=-6, spaceAfter=1, leading=12),
        "small": ParagraphStyle("small", parent=body, fontSize=8, leading=10),
        "h1": ParagraphStyle("h1", parent=ss["Heading1"], fontName="Helvetica-Bold", fontSize=13, textColor=BLU, spaceBefore=10, spaceAfter=6),
        "h2": ParagraphStyle("h2", parent=ss["Heading2"], fontName="Helvetica-Bold", fontSize=10.5, textColor=BLU, spaceBefore=8, spaceAfter=4),
        "th": ParagraphStyle("th", parent=body, fontName="Helvetica-Bold", fontSize=7.5, leading=9, alignment=0, textColor=colors.white),
        "td": ParagraphStyle("td", parent=body, fontSize=7.5, leading=9, alignment=0, spaceAfter=0),
        "td_ok": ParagraphStyle("td_ok", parent=body, fontSize=7.5, leading=9, alignment=0, textColor=VERDE, fontName="Helvetica-Bold", spaceAfter=0),
        "td_ko": ParagraphStyle("td_ko", parent=body, fontSize=7.5, leading=9, alignment=0, textColor=ROSSO, fontName="Helvetica-Bold", spaceAfter=0),
    }


def _tabella(righe: List[List[Any]], larghezze: List[float], st, header: bool = True) -> Table:
    data = []
    for i, r in enumerate(righe):
        row = []
        for c in r:
            if isinstance(c, Paragraph):
                row.append(c)
            else:
                row.append(_p(c, st["th"] if (header and i == 0) else st["td"]))
        data.append(row)
    t = Table(data, colWidths=larghezze, repeatRows=1 if header else 0, hAlign="LEFT")
    style = [
        ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#98A2B3")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 3),
        ("RIGHTPADDING", (0, 0), (-1, -1), 3),
        ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
    ]
    if header:
        style.append(("BACKGROUND", (0, 0), (-1, 0), BLU))
        style.append(("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, GRIGIO]))
    t.setStyle(TableStyle(style))
    return t


def _kv(righe: List[List[Any]], st, w1=55 * mm, w2=119 * mm) -> Table:
    data = [[_p(k, st["td"]), _p(v, st["td"])] for k, v in righe]
    t = Table(data, colWidths=[w1, w2], hAlign="LEFT")
    t.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#98A2B3")),
        ("BACKGROUND", (0, 0), (0, -1), GRIGIO),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
    ]))
    return t


def _copertina(c: canvas.Canvas, d: Dict[str, Any]):
    w, h = A4
    m = 18 * mm
    c.saveState()
    c.setStrokeColor(BLU)
    c.setLineWidth(1.2)
    c.rect(m, m, w - 2 * m, h - 2 * m)

    c.setFillColor(BLU)
    c.rect(m, h - m - 30 * mm, w - 2 * m, 30 * mm, fill=1, stroke=0)
    c.setFillColor(colors.white)
    c.setFont("Helvetica-Bold", 20)
    c.drawCentredString(w / 2, h - m - 14 * mm, "RELAZIONE TECNICA DI PROGETTO")
    c.setFont("Helvetica", 11)
    c.drawCentredString(w / 2, h - m - 22 * mm, "Impianto elettrico – D.M. 37/2008 art. 5")

    c.setFillColor(colors.black)
    y = h - m - 50 * mm
    c.setFont("Helvetica-Bold", 15)
    for riga in _spezza(d.get("nome_progetto") or d.get("oggetto") or "", 60)[:3]:
        c.drawCentredString(w / 2, y, riga)
        y -= 8 * mm
    c.setFont("Helvetica", 11)
    for riga in _spezza(d.get("oggetto") or "", 85)[:3]:
        c.drawCentredString(w / 2, y, riga)
        y -= 6 * mm

    y -= 8 * mm
    for etichetta, chiave in [("Committente", "committente"), ("Ubicazione", "indirizzo"), ("Tipologia", "tipologia")]:
        c.setFont("Helvetica-Bold", 10)
        c.drawString(m + 10 * mm, y, f"{etichetta}:")
        c.setFont("Helvetica", 10)
        c.drawString(m + 40 * mm, y, str(d.get(chiave, ""))[:90])
        y -= 7 * mm

    # Timbro e firma (sinistra) e cartiglio (destra)
    bx, by, bw, bh = m + 6 * mm, m + 6 * mm, 78 * mm, 50 * mm
    c.setStrokeColor(colors.black)
    c.setLineWidth(0.6)
    c.rect(bx, by, bw, bh)
    c.setFont("Helvetica-Bold", 8)
    c.drawString(bx + 3 * mm, by + bh - 5 * mm, "IL PROGETTISTA (timbro e firma)")
    c.setFont("Helvetica", 8)
    yy = by + bh - 10 * mm
    for riga in (d.get("progettista_blocco") or "").splitlines()[:4]:
        c.drawString(bx + 3 * mm, yy, riga[:55])
        yy -= 4 * mm
    timbro = d.get("timbro_bytes")
    if timbro:
        try:
            img = ImageReader(BytesIO(timbro))
            iw, ih = img.getSize()
            sc = min((bw - 8 * mm) / iw, 24 * mm / ih)
            c.drawImage(img, bx + 4 * mm, by + 3 * mm, iw * sc, ih * sc, mask="auto")
        except Exception:
            pass

    tw = 80 * mm
    tx, ty = w - m - 6 * mm - tw, by
    campi = [("Cod. progetto", d.get("cod_progetto", "")), ("Elaborato", d.get("n_doc", "")),
             ("Revisione", d.get("revisione", "")), ("Data", d.get("data", "")), ("Scala", "—")]
    rh = bh / len(campi)
    for i, (k, v) in enumerate(campi):
        yy = ty + bh - (i + 1) * rh
        c.rect(tx, yy, 30 * mm, rh)
        c.rect(tx + 30 * mm, yy, tw - 30 * mm, rh)
        c.setFont("Helvetica-Bold", 8)
        c.drawString(tx + 2 * mm, yy + rh / 2 - 1.2 * mm, k)
        c.setFont("Helvetica", 9)
        c.drawString(tx + 32 * mm, yy + rh / 2 - 1.2 * mm, str(v)[:40])
    c.restoreState()


def _spezza(testo: str, n: int) -> List[str]:
    parole, righe, cur = str(testo).split(), [], ""
    for p in parole:
        if len(cur) + len(p) + 1 > n and cur:
            righe.append(cur)
            cur = p
        else:
            cur = (cur + " " + p).strip()
    if cur:
        righe.append(cur)
    return righe


def _intestazione(c: canvas.Canvas, doc, d: Dict[str, Any]):
    w, h = c._pagesize
    c.saveState()
    c.setFont("Helvetica", 8)
    c.setFillColor(colors.grey)
    c.drawString(15 * mm, h - 10 * mm, f"Relazione tecnica di progetto – {d.get('nome_progetto') or d.get('oggetto', '')}"[:110])
    c.drawRightString(w - 15 * mm, h - 10 * mm, f"Cod. {d.get('cod_progetto', '')} · Rev. {d.get('revisione', '')} · {d.get('data', '')}")
    c.setStrokeColor(colors.lightgrey)
    c.line(15 * mm, h - 12 * mm, w - 15 * mm, h - 12 * mm)
    c.line(15 * mm, 12 * mm, w - 15 * mm, 12 * mm)
    c.drawString(15 * mm, 8 * mm, (d.get("progettista_nome") or "")[:80])
    c.restoreState()


def genera_pdf(d: Dict[str, Any]) -> bytes:
    """d: dizionario prodotto da app_progetti.costruisci_documento()."""
    buf = BytesIO()
    st = _styles()
    pw, ph = A4
    doc = BaseDocTemplate(buf, pagesize=A4, leftMargin=18 * mm, rightMargin=18 * mm, topMargin=18 * mm,
                          bottomMargin=18 * mm, title="Relazione tecnica di progetto",
                          author=d.get("progettista_nome", ""))
    frame_v = Frame(18 * mm, 16 * mm, pw - 36 * mm, ph - 34 * mm, id="v")
    lw, lh = landscape(A4)
    frame_o = Frame(12 * mm, 16 * mm, lw - 24 * mm, lh - 34 * mm, id="o")
    doc.addPageTemplates([
        PageTemplate(id="cover", frames=[frame_v], onPage=lambda c, dd: _copertina(c, d), pagesize=A4),
        PageTemplate(id="vert", frames=[frame_v], onPage=lambda c, dd: _intestazione(c, dd, d), pagesize=A4),
        PageTemplate(id="oriz", frames=[frame_o], onPage=lambda c, dd: _intestazione(c, dd, d), pagesize=landscape(A4)),
    ])

    s: List[Any] = [NextPageTemplate("vert"), PageBreak()]

    # Revisioni e indice
    s.append(_p("ELENCO DELLE REVISIONI", st["h1"]))
    rev = [["Rev.", "Data", "Descrizione", "Redatto", "Approvato"]]
    for r in d.get("revisioni", []):
        rev.append([r.get("Rev", ""), r.get("Data", ""), r.get("Descrizione", ""), r.get("Redatto", ""), r.get("Approvato", "")])
    s.append(_tabella(rev, [15 * mm, 25 * mm, 84 * mm, 25 * mm, 25 * mm], st))
    s.append(Spacer(1, 8))
    s.append(_p("INDICE", st["h1"]))
    for i, (titolo, _) in enumerate(d["capitoli"], start=1):
        s.append(_p(f"{i}. {titolo}", st["body"]))
    s.append(PageBreak())

    for i, (titolo, blocchi) in enumerate(d["capitoli"], start=1):
        s.append(_p(f"{i}. {titolo.upper()}", st["h1"]))
        for b in blocchi:
            s.extend(_render_blocco(b, st, d))
        s.append(Spacer(1, 6))

    # Tabelle di calcolo in orizzontale
    s.append(NextPageTemplate("oriz"))
    s.append(PageBreak())
    n_cap = len(d["capitoli"]) + 1
    s.append(_p(f"{n_cap}. TABELLE DI CALCOLO E VERIFICA DELLE LINEE", st["h1"]))
    s.extend(_tabelle_linee(d, st))

    # Firma
    s.append(NextPageTemplate("vert"))
    s.append(PageBreak())
    s.append(_p(f"{n_cap + 1}. ALLEGATI E SOTTOSCRIZIONE", st["h1"]))
    for a in d.get("allegati", []):
        s.append(_p(f"• {a}", st["bullet"]))
    s.append(Spacer(1, 18))
    firma = [[_p(f"{d.get('luogo_firma', '')}, {d.get('data', '')}", st["body"]),
              _p("Il Progettista<br/><br/><br/>______________________________<br/>" + escape(d.get("progettista_nome", "")), st["body"])]]
    ft = Table(firma, colWidths=[80 * mm, 94 * mm])
    ft.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP")]))
    s.append(KeepTogether(ft))

    doc.build(s, canvasmaker=_NumberedCanvas)
    return buf.getvalue()


def _render_blocco(b: Dict[str, Any], st, d) -> List[Any]:
    tipo = b.get("tipo")
    if tipo == "titolo":
        return [_p(b["testo"], st["h2"])]
    if tipo == "testo":
        return [_p(par, st["body"]) for par in str(b["testo"]).split("\n\n") if par.strip()]
    if tipo == "elenco":
        return [_p(f"• {x}", st["bullet"]) for x in b["voci"]]
    if tipo == "kv":
        return [_kv(b["righe"], st), Spacer(1, 4)]
    if tipo == "tabella":
        return [_tabella(b["righe"], [w * mm for w in b["larghezze"]], st), Spacer(1, 4)]
    return []


def _tabelle_linee(d: Dict[str, Any], st) -> List[Any]:
    out: List[Any] = []
    out.append(_p("Dati delle linee", st["h2"]))
    h = ["Linea", "Quadro", "Descrizione", "Fasi", "P [kW]", "Ku", "cosφ", "L [m]", "Cavo", "Posa",
         "Sez. [mm²]", "PE [mm²]", "Protezione", "In [A]", "PdI [kA]", "Differenziale"]
    righe = [h]
    for l in d["linee"]:
        righe.append([l["sigla"], l["quadro"], l["descrizione"], l["fasi"], f"{l['potenza_kw']:.2f}", f"{l['ku']:.2f}",
                      f"{l['cosphi']:.2f}", f"{l['lunghezza_m']:.0f}", l["tipo_cavo"], l["posa"],
                      f"{l['sezione_mm2']:g}", f"{l['sezione_pe_mm2']:g}", f"{l['protezione'].split()[0]} curva {l['curva']}",
                      f"{l['in_a']:.0f}", f"{l['pdi_ka']:g}",
                      f"{l['diff_tipo']} {l['idn_ma']:.0f} mA" if l["diff_tipo"] != "Nessuno" else "—"])
    out.append(_tabella(righe, [x * mm for x in [12, 12, 38, 11, 12, 10, 11, 11, 22, 11, 14, 13, 26, 11, 12, 27]], st))
    out.append(Spacer(1, 6))

    out.append(_p("Risultati di calcolo", st["h2"]))
    h = ["Linea", "Ib [A]", "Iz0 [A]", "k1·k2", "Iz [A]", "ΔV linea [%]", "ΔV tot [%]", "Icc max [kA]",
         "Icc min [A]", "Im [A]", "t amm. [s]", "Zs [Ω]", "Esito"]
    righe = [h]
    for l, r in zip(d["linee"], d["risultati"]):
        esito = _p(r["esito_sintetico"], st["td_ok"] if r["conforme"] else st["td_ko"])
        righe.append([l["sigla"], f"{r['ib_a']:.1f}", f"{r['iz0_a']:.0f}" if r["iz0_a"] else "man.",
                      f"{r['k_temp'] * r['k_gruppo']:.2f}", f"{r['iz_a']:.1f}", f"{r['dv_perc']:.2f}",
                      f"{r['dv_tot_perc']:.2f}", f"{r['icc_max_ka']:.1f}", f"{r['icc_min_a']:.0f}",
                      f"{r['im_a']:.0f}", f"{r['t_amm_s']:.2f}", f"{r['zs_ohm']:.3f}", esito])
    out.append(_tabella(righe, [x * mm for x in [14, 16, 16, 14, 16, 20, 18, 20, 18, 16, 16, 16, 73]], st))
    out.append(Spacer(1, 6))

    out.append(_p("Dettaglio delle verifiche", st["h2"]))
    righe = [["Linea", "Verifica", "Esito", "Dettaglio"]]
    for r in d["risultati"]:
        if r["errore"]:
            righe.append([r["sigla"], "Dati di ingresso", _p("NON VERIFICATA", st["td_ko"]), r["errore"]])
            continue
        for v in r["verifiche"]:
            righe.append([r["sigla"], v["nome"], _p("OK" if v["esito"] else "NON OK", st["td_ok"] if v["esito"] else st["td_ko"]), v["dettaglio"]])
        for a in r["avvisi"]:
            righe.append([r["sigla"], "Nota", "—", a])
    out.append(_tabella(righe, [x * mm for x in [16, 32, 22, 203]], st))
    return out
