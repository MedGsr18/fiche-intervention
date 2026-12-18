#!/usr/bin/env python3
"""Génère Fiche_intervention_SAS.xlsx et .docx dans public/."""

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.drawing.image import Image as XLImage

from docx import Document
from docx.shared import Mm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "public"
LOGO = OUT / "logo-sas-informatique.png"

RED = "C4122F"
INK = "1A2332"
MUTED = "5A6577"
LINE = "C5CCD6"
SOFT = "F7F8FA"

thin = Border(
    left=Side(style="thin", color=LINE),
    right=Side(style="thin", color=LINE),
    top=Side(style="thin", color=LINE),
    bottom=Side(style="thin", color=LINE),
)
bottom_only = Border(bottom=Side(style="thin", color=LINE))
red_fill = PatternFill("solid", fgColor=RED)
soft_fill = PatternFill("solid", fgColor=SOFT)
header_font = Font(name="Calibri", bold=True, size=16, color=INK)
section_font = Font(name="Calibri", bold=True, size=11, color=INK)
label_font = Font(name="Calibri", bold=True, size=8, color=MUTED)
normal_font = Font(name="Calibri", size=10, color=INK)
white_font = Font(name="Calibri", bold=True, size=10, color="FFFFFF")
check_font = Font(name="Calibri", size=9, color=INK)


def style_cell(cell, font=None, fill=None, align=None, border=None):
    if font:
        cell.font = font
    if fill:
        cell.fill = fill
    if align:
        cell.alignment = align
    if border:
        cell.border = border


def merge_write(ws, start, end, value="", font=None, fill=None, align=None, border=None):
    ws.merge_cells(
        start_row=start[0],
        start_column=start[1],
        end_row=end[0],
        end_column=end[1],
    )
    cell = ws.cell(start[0], start[1], value)
    style_cell(cell, font=font, fill=fill, align=align, border=border)
    if border:
        for r in range(start[0], end[0] + 1):
            for c in range(start[1], end[1] + 1):
                ws.cell(r, c).border = border
    return cell


def build_excel() -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Fiche intervention"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.print_area = "A1:J40"
    ws.page_margins.left = 0.4
    ws.page_margins.right = 0.4
    ws.page_margins.top = 0.4
    ws.page_margins.bottom = 0.4

    for i, w in enumerate([14, 14, 12, 12, 12, 12, 12, 12, 12, 12], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.row_dimensions[1].height = 32
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 10

    if LOGO.exists():
        img = XLImage(str(LOGO))
        img.height = 36
        img.width = int(36 * (1085 / 415))
        ws.add_image(img, "A1")
    else:
        merge_write(
            ws,
            (1, 1),
            (1, 5),
            "SAS INFORMATIQUE",
            Font(name="Calibri", bold=True, size=14, color=RED),
            align=Alignment(vertical="center"),
        )

    merge_write(
        ws,
        (2, 1),
        (2, 5),
        "Fiche d'intervention",
        header_font,
        align=Alignment(vertical="center"),
    )

    ws.cell(1, 6, "N° fiche").font = label_font
    ws.merge_cells("G1:H1")
    ws.cell(1, 7, "").border = bottom_only
    ws.cell(1, 9, "Date").font = label_font
    ws.cell(1, 10, "").border = bottom_only

    ws.cell(2, 6, "Arrivée").font = label_font
    ws.merge_cells("G2:H2")
    ws.cell(2, 7, "").border = bottom_only
    ws.cell(2, 9, "Départ").font = label_font
    ws.cell(2, 10, "").border = bottom_only

    for c in range(1, 11):
        ws.cell(3, c).border = Border(bottom=Side(style="medium", color=RED))

    r = 4
    merge_write(
        ws,
        (r, 1),
        (r, 10),
        "1–2  Client & technicien",
        white_font,
        red_fill,
        Alignment(vertical="center", indent=1),
    )
    ws.row_dimensions[r].height = 18

    r = 5
    labels = [("Nom / Société", 1, 4), ("Contact sur place", 5, 7), ("Technicien", 8, 10)]
    for text, a, _b in labels:
        ws.cell(r, a, text).font = label_font
    r = 6
    for _text, a, b in labels:
        merge_write(ws, (r, a), (r, b), "", border=thin)
    ws.row_dimensions[r].height = 20

    r = 7
    labels2 = [("Adresse", 1, 5), ("Téléphone", 6, 7), ("Email", 8, 10)]
    for text, a, _b in labels2:
        ws.cell(r, a, text).font = label_font
    r = 8
    for _text, a, b in labels2:
        merge_write(ws, (r, a), (r, b), "", border=thin)
    ws.row_dimensions[r].height = 20

    r = 9
    merge_write(
        ws,
        (r, 1),
        (r, 10),
        "3–4  Équipement & nature",
        white_font,
        red_fill,
        Alignment(vertical="center", indent=1),
    )

    r = 10
    ws.cell(r, 1, "Type de matériel (plusieurs possibles)").font = label_font
    ws.merge_cells("A10:E10")
    ws.cell(r, 6, "Nature").font = label_font
    ws.merge_cells("F10:J10")

    materiel = [
        "☐ Ordinateur",
        "☐ Imprimante",
        "☐ Photocopieur",
        "☐ Serveur",
        "☐ Réseau / Switch",
        "☐ Autre",
    ]
    nature = [
        "☐ Dépannage",
        "☐ Maintenance",
        "☐ Installation",
        "☐ Configuration",
        "☐ Formation",
        "☐ Autre",
    ]

    ws.cell(11, 1, materiel[0]).font = check_font
    ws.cell(11, 2, materiel[1]).font = check_font
    ws.merge_cells("B11:C11")
    ws.cell(11, 4, materiel[2]).font = check_font
    ws.merge_cells("D11:E11")
    ws.cell(11, 6, nature[0]).font = check_font
    ws.cell(11, 7, nature[1]).font = check_font
    ws.merge_cells("G11:H11")
    ws.cell(11, 9, nature[2]).font = check_font
    ws.merge_cells("I11:J11")

    ws.cell(12, 1, materiel[3]).font = check_font
    ws.cell(12, 2, materiel[4]).font = check_font
    ws.merge_cells("B12:C12")
    ws.cell(12, 4, materiel[5]).font = check_font
    ws.merge_cells("D12:E12")
    ws.cell(12, 6, nature[3]).font = check_font
    ws.cell(12, 7, nature[4]).font = check_font
    ws.merge_cells("G12:H12")
    ws.cell(12, 9, nature[5]).font = check_font
    ws.merge_cells("I12:J12")

    r = 13
    headers = [
        (1, 2, "Type / description"),
        (3, 4, "Marque / Modèle"),
        (5, 6, "N° Série"),
        (7, 8, "Système / OS"),
        (9, 10, "N° Inventaire"),
    ]
    for a, b, t in headers:
        merge_write(
            ws,
            (r, a),
            (r, b),
            t,
            Font(name="Calibri", bold=True, size=8, color=MUTED),
            soft_fill,
            Alignment(horizontal="center", vertical="center"),
            thin,
        )
    ws.row_dimensions[r].height = 16

    for i in range(4):
        r = 14 + i
        for a, b, _ in headers:
            merge_write(ws, (r, a), (r, b), "", border=thin)
        ws.row_dimensions[r].height = 22

    r = 18
    merge_write(
        ws,
        (r, 1),
        (r, 5),
        "5  Problème signalé",
        white_font,
        red_fill,
        Alignment(vertical="center", indent=1),
    )
    merge_write(
        ws,
        (r, 6),
        (r, 10),
        "6  Diagnostic",
        white_font,
        red_fill,
        Alignment(vertical="center", indent=1),
    )
    for rr in range(19, 22):
        merge_write(ws, (rr, 1), (rr, 5), "", border=thin)
        merge_write(ws, (rr, 6), (rr, 10), "", border=thin)
        ws.row_dimensions[rr].height = 18

    r = 22
    merge_write(
        ws,
        (r, 1),
        (r, 10),
        "7  Travaux effectués",
        white_font,
        red_fill,
        Alignment(vertical="center", indent=1),
    )
    for rr in range(23, 26):
        merge_write(ws, (rr, 1), (rr, 10), "", border=thin)
        ws.row_dimensions[rr].height = 18

    r = 26
    ws.cell(r, 1, "Pièces remplacées").font = label_font
    ws.cell(r, 3, "☐ Oui").font = check_font
    ws.cell(r, 4, "☐ Non").font = check_font
    ws.cell(r, 6, "Détail pièces").font = label_font
    merge_write(ws, (r, 7), (r, 10), "", border=thin)
    ws.row_dimensions[r].height = 20

    r = 27
    merge_write(
        ws,
        (r, 1),
        (r, 10),
        "8  Résultat",
        white_font,
        red_fill,
        Alignment(vertical="center", indent=1),
    )
    r = 28
    ws.cell(r, 1, "☐ Résolu").font = check_font
    ws.cell(r, 3, "☐ Partiel").font = check_font
    ws.cell(r, 5, "☐ Non résolu").font = check_font
    ws.cell(r, 7, "☐ À suivre").font = check_font
    r = 29
    ws.cell(r, 1, "Observations / recommandations").font = label_font
    for rr in range(30, 32):
        merge_write(ws, (rr, 1), (rr, 10), "", border=thin)
        ws.row_dimensions[rr].height = 18

    r = 33
    merge_write(
        ws,
        (r, 1),
        (r, 5),
        "Signature technicien",
        section_font,
        soft_fill,
        Alignment(horizontal="center"),
        thin,
    )
    merge_write(
        ws,
        (r, 6),
        (r, 10),
        "Signature client",
        section_font,
        soft_fill,
        Alignment(horizontal="center"),
        thin,
    )
    for rr in range(34, 38):
        merge_write(ws, (rr, 1), (rr, 5), "", border=thin)
        merge_write(ws, (rr, 6), (rr, 10), "", border=thin)
        ws.row_dimensions[rr].height = 16
    r = 38
    merge_write(
        ws,
        (r, 1),
        (r, 5),
        "Nom & cachet",
        label_font,
        align=Alignment(horizontal="center"),
        border=thin,
    )
    merge_write(
        ws,
        (r, 6),
        (r, 10),
        "Nom & cachet",
        label_font,
        align=Alignment(horizontal="center"),
        border=thin,
    )

    r = 40
    merge_write(
        ws,
        (r, 1),
        (r, 10),
        "Document confidentiel — À conserver dans le dossier client · Format 1 page A4",
        Font(name="Calibri", size=8, color=MUTED, italic=True),
        align=Alignment(horizontal="center"),
    )

    path = OUT / "Fiche_intervention_SAS.xlsx"
    wb.save(path)
    return path


def set_run_font(run, size=10, bold=False, color=None, name="Calibri"):
    run.font.name = name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold
    if color:
        run.font.color.rgb = RGBColor.from_string(color)


def shade_cell(cell, hex_color):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}" w:val="clear"/>')
    tcPr.append(shd)


def set_cell_border(cell, color=LINE, sz="8"):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    tcBorders = parse_xml(
        f"<w:tcBorders {nsdecls('w')}>"
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f"</w:tcBorders>"
    )
    tcPr.append(tcBorders)


def clear_para(p):
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)


def add_label_field(cell, label, height_lines=1):
    p = cell.paragraphs[0]
    clear_para(p)
    run = p.add_run(label)
    set_run_font(run, 8, True, MUTED)
    for _ in range(height_lines):
        p2 = cell.add_paragraph()
        clear_para(p2)
        run2 = p2.add_run(" ")
        set_run_font(run2, 10, False, INK)
    set_cell_border(cell)


def section_title(doc, text):
    t = doc.add_table(rows=1, cols=1)
    cell = t.cell(0, 0)
    shade_cell(cell, RED)
    p = cell.paragraphs[0]
    clear_para(p)
    run = p.add_run(text)
    set_run_font(run, 10, True, "FFFFFF")
    set_cell_border(cell, RED)
    sp = doc.add_paragraph()
    clear_para(sp)
    sp.paragraph_format.space_after = Pt(2)


def build_word() -> Path:
    doc = Document()
    section = doc.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.left_margin = Mm(12)
    section.right_margin = Mm(12)
    section.top_margin = Mm(10)
    section.bottom_margin = Mm(10)

    head = doc.add_table(rows=2, cols=2)
    left = head.cell(0, 0)
    right = head.cell(0, 1)
    left.merge(head.cell(1, 0))

    if LOGO.exists():
        p = left.paragraphs[0]
        clear_para(p)
        run = p.add_run()
        run.add_picture(str(LOGO), width=Mm(38))
        p2 = left.add_paragraph()
        clear_para(p2)
        r = p2.add_run("Fiche d'intervention")
        set_run_font(r, 14, True, INK)
    else:
        p = left.paragraphs[0]
        r = p.add_run("SAS INFORMATIQUE")
        set_run_font(r, 12, True, RED)
        p2 = left.add_paragraph()
        r2 = p2.add_run("Fiche d'intervention")
        set_run_font(r2, 14, True, INK)

    meta = right.paragraphs[0]
    clear_para(meta)
    for label in ["N° fiche : ______________", "Date : ______________"]:
        if meta.text:
            meta = right.add_paragraph()
            clear_para(meta)
        run = meta.add_run(label)
        set_run_font(run, 9, False, INK)
    meta2 = right.add_paragraph()
    clear_para(meta2)
    run = meta2.add_run("Arrivée : ________   Départ : ________")
    set_run_font(run, 9, False, INK)

    sep = doc.add_paragraph()
    clear_para(sep)
    sepPr = sep._p.get_or_add_pPr()
    pBdr = parse_xml(
        f"<w:pBdr {nsdecls('w')}>"
        f'<w:bottom w:val="single" w:sz="18" w:space="1" w:color="{RED}"/>'
        f"</w:pBdr>"
    )
    sepPr.append(pBdr)

    section_title(doc, "1–2  Client & technicien")
    t = doc.add_table(rows=2, cols=3)
    t.style = "Table Grid"
    for i, lab in enumerate(["Nom / Société", "Contact sur place", "Technicien"]):
        add_label_field(t.cell(0, i), lab, 1)
    for i, lab in enumerate(["Adresse", "Téléphone", "Email"]):
        add_label_field(t.cell(1, i), lab, 1)

    sp = doc.add_paragraph()
    clear_para(sp)
    section_title(doc, "3–4  Équipement & nature")

    p = doc.add_paragraph()
    clear_para(p)
    run = p.add_run(
        "Type de matériel (plusieurs possibles) :  ☐ Ordinateur  ☐ Imprimante  "
        "☐ Photocopieur  ☐ Serveur  ☐ Réseau / Switch  ☐ Autre"
    )
    set_run_font(run, 9, False, INK)

    p = doc.add_paragraph()
    clear_para(p)
    run = p.add_run(
        "Nature :  ☐ Dépannage  ☐ Maintenance  ☐ Installation  "
        "☐ Configuration  ☐ Formation  ☐ Autre"
    )
    set_run_font(run, 9, False, INK)

    eq = doc.add_table(rows=5, cols=5)
    eq.style = "Table Grid"
    for i, h in enumerate(
        ["Type / description", "Marque / Modèle", "N° Série", "Système / OS", "N° Inventaire"]
    ):
        cell = eq.cell(0, i)
        shade_cell(cell, SOFT)
        p = cell.paragraphs[0]
        clear_para(p)
        run = p.add_run(h)
        set_run_font(run, 8, True, MUTED)
        set_cell_border(cell)
    for row in range(1, 5):
        for col in range(5):
            cell = eq.cell(row, col)
            p = cell.paragraphs[0]
            clear_para(p)
            p.add_run(" ").font.size = Pt(12)
            set_cell_border(cell)

    sp = doc.add_paragraph()
    clear_para(sp)
    t56 = doc.add_table(rows=2, cols=2)
    t56.style = "Table Grid"
    for i, title in enumerate(["5  Problème signalé", "6  Diagnostic"]):
        cell = t56.cell(0, i)
        shade_cell(cell, RED)
        p = cell.paragraphs[0]
        clear_para(p)
        run = p.add_run(title)
        set_run_font(run, 10, True, "FFFFFF")
        set_cell_border(cell, RED)
        body = t56.cell(1, i)
        p = body.paragraphs[0]
        clear_para(p)
        for _ in range(3):
            body.add_paragraph().paragraph_format.space_after = Pt(0)
        set_cell_border(body)

    sp = doc.add_paragraph()
    clear_para(sp)
    section_title(doc, "7  Travaux effectués")
    t7 = doc.add_table(rows=2, cols=1)
    t7.style = "Table Grid"
    body = t7.cell(0, 0)
    p = body.paragraphs[0]
    clear_para(p)
    for _ in range(3):
        body.add_paragraph().paragraph_format.space_after = Pt(0)
    set_cell_border(body)
    row = t7.cell(1, 0)
    p = row.paragraphs[0]
    clear_para(p)
    run = p.add_run(
        "Pièces remplacées :  ☐ Oui  ☐ Non      Détail pièces : _______________________________"
    )
    set_run_font(run, 9, False, INK)
    set_cell_border(row)

    sp = doc.add_paragraph()
    clear_para(sp)
    section_title(doc, "8  Résultat")
    p = doc.add_paragraph()
    clear_para(p)
    run = p.add_run("☐ Résolu    ☐ Partiel    ☐ Non résolu    ☐ À suivre")
    set_run_font(run, 9, False, INK)
    t8 = doc.add_table(rows=2, cols=1)
    t8.style = "Table Grid"
    lab = t8.cell(0, 0)
    p = lab.paragraphs[0]
    clear_para(p)
    run = p.add_run("Observations / recommandations")
    set_run_font(run, 8, True, MUTED)
    set_cell_border(lab)
    body = t8.cell(1, 0)
    p = body.paragraphs[0]
    clear_para(p)
    for _ in range(2):
        body.add_paragraph().paragraph_format.space_after = Pt(0)
    set_cell_border(body)

    sp = doc.add_paragraph()
    clear_para(sp)
    sig = doc.add_table(rows=3, cols=2)
    sig.style = "Table Grid"
    for i, title in enumerate(["Signature technicien", "Signature client"]):
        cell = sig.cell(0, i)
        shade_cell(cell, SOFT)
        p = cell.paragraphs[0]
        clear_para(p)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(title)
        set_run_font(run, 10, True, INK)
        set_cell_border(cell)
        space = sig.cell(1, i)
        p = space.paragraphs[0]
        clear_para(p)
        for _ in range(4):
            space.add_paragraph().paragraph_format.space_after = Pt(0)
        set_cell_border(space)
        foot = sig.cell(2, i)
        p = foot.paragraphs[0]
        clear_para(p)
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run("Nom & cachet")
        set_run_font(run, 8, True, MUTED)
        set_cell_border(foot)

    foot = doc.add_paragraph()
    clear_para(foot)
    foot.alignment = WD_ALIGN_PARAGRAPH.CENTER
    foot.paragraph_format.space_before = Pt(8)
    run = foot.add_run(
        "Document confidentiel — À conserver dans le dossier client · Format 1 page A4"
    )
    set_run_font(run, 8, False, MUTED)
    run.italic = True

    path = OUT / "Fiche_intervention_SAS.docx"
    doc.save(path)
    return path


if __name__ == "__main__":
    OUT.mkdir(parents=True, exist_ok=True)
    xlsx = build_excel()
    docx = build_word()
    print(f"Excel: {xlsx} ({xlsx.stat().st_size} bytes)")
    print(f"Word:  {docx} ({docx.stat().st_size} bytes)")
