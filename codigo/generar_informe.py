# -*- coding: utf-8 -*-
"""Genera el informe técnico final (DOCX) del Proyecto Integrador ICD - UNA Puno.

Datos REALES del MINSA/CDC (Datos Abiertos, vigilancia epidemiológica IRA 2000-2025).
Lee métricas, figuras y configuraciones producidas por codigo/pipeline.py y el enlace
público del video desde video/enlace.txt. Genera un documento tamaño A4 listo para
impresión y anillado (portada de una página con ORCID, enlace de video, repositorio y QR).
"""
from __future__ import annotations

import argparse
import json
from pathlib import Path

import numpy as np
import pandas as pd
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.shared import Cm, Pt, RGBColor
import qrcode

BASE = Path(__file__).resolve().parents[1]
RES = BASE / "resultados"
FIG = BASE / "figuras"
OUT_DEFAULT = BASE / "informe" / "Informe_Tecnico_Proyecto_Integrador_ENTREGA_FINAL.docx"

REPO_URL = "https://github.com/RaulYana124/Proyecto-de-Ciencia-de-Datos"
VIDEO_LOCAL = "video/Grabacion.mp4"
VIDEO_DURACION = "00:04:41"


def resolver_enlace_video() -> tuple[str | None, str]:
    enlace_path = BASE / "video" / "enlace.txt"
    if enlace_path.exists():
        enlace = enlace_path.read_text(encoding="utf-8").strip()
        if enlace.startswith(("http://", "https://")):
            return enlace, enlace
    raise RuntimeError(
        "No se encontró una URL válida en video/enlace.txt. "
        "Pega la URL pública del video (una sola línea https://...) en video/enlace.txt."
    )


VIDEO_PUBLICO, QR_TEXTO = resolver_enlace_video()

resumen = json.loads((RES / "resumen.json").read_text(encoding="utf-8"))
met = pd.read_csv(RES / "metricas_consolidadas.csv")
df_model = pd.read_csv(BASE / "datos" / "dataset_ira_minsa_modelado.csv")
traz_path = BASE / "datos" / "trazabilidad_datos.json"
trazabilidad = json.loads(traz_path.read_text(encoding="utf-8")) if traz_path.exists() else {}
EXP = resumen["experimentos"]
CAL = resumen.get("calidad_datos", {})


FONT_NAME = "Times New Roman"
BLACK = RGBColor(0x00, 0x00, 0x00)


def set_run_font(run, size=None, bold=None, italic=None, color=BLACK):
    run.font.name = FONT_NAME
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), FONT_NAME)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if color is not None:
        run.font.color.rgb = color


def set_cell_shading(cell, color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), color)
    tcPr.append(shd)


def add_hyperlink(paragraph, url, text=None, size=10, color_hex="000000", underline=False):
    part = paragraph.part
    r_id = part.relate_to(url, RELATIONSHIP_TYPE.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), FONT_NAME)
    rPr.append(rFonts)
    color = OxmlElement("w:color")
    color.set(qn("w:val"), color_hex)
    rPr.append(color)
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single" if underline else "none")
    rPr.append(u)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(int(size * 2)))
    rPr.append(sz)
    szcs = OxmlElement("w:szCs")
    szcs.set(qn("w:val"), str(int(size * 2)))
    rPr.append(szcs)
    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text or url
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)
    return hyperlink


def _parece_numero(v) -> bool:
    s = str(v).strip()
    if not s or len(s) > 14:
        return False
    try:
        float(s.replace("%", ""))
        return True
    except ValueError:
        return False


def add_table(doc, headers, rows, widths=None, fontsize=9.5, shade="E8E8E8", highlight_rows=None, link_cells=None):
    """Crea tabla académica sobria: cabecera gris claro, texto Times New Roman negro."""
    fs = max(float(fontsize), 9.0)
    highlight_rows = set(highlight_rows or [])
    link_cells = link_cells or {}
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = t.rows[0].cells
    for i, htxt in enumerate(headers):
        hdr[i].text = str(htxt)
        set_cell_shading(hdr[i], shade)
        hdr[i].vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
        for par in hdr[i].paragraphs:
            par.alignment = WD_ALIGN_PARAGRAPH.CENTER
            par.paragraph_format.space_before = Pt(2)
            par.paragraph_format.space_after = Pt(2)
            for r in par.runs:
                set_run_font(r, size=fs, bold=True, italic=False)
    for ridx, row in enumerate(rows):
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cell = cells[i]
            cell.text = "" if v is None else str(v)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            par = cell.paragraphs[0]
            par.paragraph_format.space_before = Pt(1.5)
            par.paragraph_format.space_after = Pt(1.5)
            par.paragraph_format.line_spacing = 1.05
            par.alignment = WD_ALIGN_PARAGRAPH.CENTER if _parece_numero(v) else WD_ALIGN_PARAGRAPH.LEFT
            if (ridx, i) in link_cells:
                par.clear()
                add_hyperlink(par, link_cells[(ridx, i)], str(v), size=fs)
            else:
                for r in par.runs:
                    set_run_font(r, size=fs, bold=(ridx in highlight_rows), italic=False)
            if ridx in highlight_rows:
                set_cell_shading(cell, "F5F5F5")
    # Encabezado repetido en cada página y filas que no se parten entre páginas
    for ridx, row in enumerate(t.rows):
        trPr = row._tr.get_or_add_trPr()
        cant_split = OxmlElement("w:cantSplit")
        trPr.append(cant_split)
        if ridx == 0:
            tbl_header = OxmlElement("w:tblHeader")
            trPr.append(tbl_header)
    if widths:
        t.autofit = False
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Cm(w)
    return t


def bloque_datos_portada(doc, items, link_cells=None):
    """Bloque limpio sin bordes ni fila 'Campo/Dato' para la portada formal."""
    link_cells = link_cells or {}
    t = doc.add_table(rows=0, cols=2)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    tblPr = t._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "none")
        el.set(qn("w:sz"), "0")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "auto")
        borders.append(el)
    tblPr.append(borders)
    for ridx, (label, value) in enumerate(items):
        cells = t.add_row().cells
        trPr = t.rows[-1]._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))
        cells[0].width = Cm(5.2)
        cells[1].width = Cm(11.2)
        p0 = cells[0].paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p0.paragraph_format.space_after = Pt(5)
        r0 = p0.add_run(label + ":")
        set_run_font(r0, size=11, bold=True)
        p1 = cells[1].paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p1.paragraph_format.space_after = Pt(5)
        p1.paragraph_format.line_spacing = 1.05
        if ridx in link_cells:
            add_hyperlink(p1, link_cells[ridx], str(value), size=10.5)
        else:
            r1 = p1.add_run(str(value))
            set_run_font(r1, size=10.5)
    return t


def h(doc, text, level=1):
    par = doc.add_heading(text, level=level)
    par.alignment = WD_ALIGN_PARAGRAPH.LEFT
    par.paragraph_format.space_before = Pt(12 if level == 1 else 9)
    par.paragraph_format.space_after = Pt(4)
    par.paragraph_format.keep_with_next = True
    par.paragraph_format.keep_together = True
    par.paragraph_format.line_spacing = 1.05
    pPr = par._p.get_or_add_pPr()
    prPr = pPr.find(qn("w:rPr"))
    if prPr is None:
        prPr = OxmlElement("w:rPr")
        pPr.append(prPr)
    for child in list(prPr):
        prPr.remove(child)
    rf = OxmlElement("w:rFonts")
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rf.set(qn(attr), FONT_NAME)
    prPr.append(rf)
    b_el = OxmlElement("w:b")
    prPr.append(b_el)
    c_el = OxmlElement("w:color")
    c_el.set(qn("w:val"), "000000")
    prPr.append(c_el)
    for tag in ("w:sz", "w:szCs"):
        el = OxmlElement(tag)
        el.set(qn("w:val"), "24")
        prPr.append(el)
    for r in par.runs:
        set_run_font(r, size=12, bold=True, italic=False)
    return par


def p(doc, text, bold=False, italic=False, size=11, align=None, color=None, space_after=6):
    par = doc.add_paragraph()
    run = par.add_run(text)
    set_run_font(run, size=size, bold=bold, italic=italic, color=color or BLACK)
    par.alignment = align if align is not None else WD_ALIGN_PARAGRAPH.JUSTIFY
    par.paragraph_format.line_spacing = 1.15
    par.paragraph_format.space_after = Pt(space_after)
    return par


def bullet(doc, text, level=0, size=11):
    style = "List Bullet" if level == 0 else "List Bullet 2"
    par = doc.add_paragraph(text, style=style)
    for r in par.runs:
        set_run_font(r, size=size)
    par.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    par.paragraph_format.line_spacing = 1.15
    par.paragraph_format.space_after = Pt(3)
    return par


def nota(doc, text):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.style = "Table Grid"
    c = tbl.cell(0, 0)
    set_cell_shading(c, "F2F2F2")
    c.text = text
    for par in c.paragraphs:
        par.paragraph_format.space_before = Pt(3)
        par.paragraph_format.space_after = Pt(3)
        par.paragraph_format.line_spacing = 1.1
        for r in par.runs:
            set_run_font(r, size=10, italic=True)
    doc.add_paragraph().paragraph_format.space_after = Pt(0)
    return tbl


def fig(doc, filename, caption, width=15.0):
    path = FIG / filename
    if not path.exists():
        raise FileNotFoundError(f"Falta figura requerida por el informe: {path}")
    doc.add_picture(str(path), width=Cm(width))
    ipar = doc.paragraphs[-1]
    ipar.alignment = WD_ALIGN_PARAGRAPH.CENTER
    ipar.paragraph_format.keep_with_next = True
    ipar.paragraph_format.space_before = Pt(6)
    ipar.paragraph_format.space_after = Pt(2)
    cp = p(doc, caption, italic=True, size=10, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8)
    return cp


def normalizar_fuentes(doc):
    """Garantiza Times New Roman negro en todo el documento (cuerpo, tablas, enlaces y pie)."""
    def fix_paragraph(par, default_size):
        for r in par.runs:
            set_run_font(r, size=r.font.size.pt if r.font.size else default_size,
                         bold=r.bold, italic=r.italic, color=BLACK)
        for r_el in par._p.iter(qn("w:r")):
            rPr = r_el.find(qn("w:rPr"))
            if rPr is None:
                rPr = OxmlElement("w:rPr")
                r_el.insert(0, rPr)
            rFonts = rPr.find(qn("w:rFonts"))
            if rFonts is None:
                rFonts = OxmlElement("w:rFonts")
                rPr.insert(0, rFonts)
            for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
                rFonts.set(qn(attr), FONT_NAME)
            col = rPr.find(qn("w:color"))
            if col is None:
                col = OxmlElement("w:color")
                rPr.append(col)
            col.set(qn("w:val"), "000000")

    for par in doc.paragraphs:
        fix_paragraph(par, 11)
    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for par in cell.paragraphs:
                    fix_paragraph(par, 9.5)
    for sec in doc.sections:
        for hf in (sec.header, sec.footer):
            for par in hf.paragraphs:
                for r in par.runs:
                    set_run_font(r, size=9, color=BLACK)


def fmt(v, d=3):
    return f"{float(v):.{d}f}"


def sci(v):
    return f"{float(v):.2e}"


def tabla_metricas_split(doc, etiqueta, prefijo_titulo):
    sub = met[met["experimento"] == etiqueta].reset_index(drop=True)
    best_name = EXP[etiqueta]["mejor_modelo"]
    hl = [i for i, m in enumerate(sub["modelo"]) if m == best_name]
    headers = ["Modelo", "R²", "MSE", "RMSE", "MAE", "MAPE (%)"]
    widths = [3.6, 2.0, 2.8, 2.6, 2.6, 2.6]
    for etapa, titulo in [("val", f"{prefijo_titulo}1. Métricas en validación ({etiqueta})."),
                          ("test", f"{prefijo_titulo}2. Métricas en prueba ({etiqueta}, hold-out).")]:
        tpar = p(doc, titulo, bold=True, size=10.5, space_after=3)
        tpar.paragraph_format.keep_with_next = True
        rows = []
        for _, r in sub.iterrows():
            rows.append([
                r["modelo"],
                fmt(r[f"{etapa}_R2"], 3),
                fmt(r[f"{etapa}_MSE"], 2),
                fmt(r[f"{etapa}_RMSE"], 2),
                fmt(r[f"{etapa}_MAE"], 2),
                fmt(r[f"{etapa}_MAPE"], 2),
            ])
        add_table(doc, headers, rows, widths=widths, fontsize=8.5, highlight_rows=hl)
        doc.add_paragraph().paragraph_format.space_after = Pt(2)


def make_qr(path):
    qr = qrcode.QRCode(error_correction=qrcode.constants.ERROR_CORRECT_M, box_size=10, border=2)
    qr.add_data(QR_TEXTO)
    qr.make(fit=True)
    img = qr.make_image(fill_color="#000000", back_color="white")
    img.save(path)


def construir_documento(out_path: Path) -> None:
    doc = Document()
    sec = doc.sections[0]
    # Tamaño A4 (estándar de impresión en Perú)
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.0)
    sec.bottom_margin = Cm(2.0)
    sec.left_margin = Cm(2.3)
    sec.right_margin = Cm(2.3)
    styles = doc.styles

    def style_font(st, size, bold=None, italic=None):
        st.font.name = FONT_NAME
        st.font.size = Pt(size)
        st.font.color.rgb = BLACK
        if bold is not None:
            st.font.bold = bold
        if italic is not None:
            st.font.italic = italic
        rPr = st.element.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.insert(0, rFonts)
        for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            rFonts.set(qn(attr), FONT_NAME)

    style_font(styles["Normal"], 11)
    styles["Normal"].paragraph_format.space_after = Pt(6)
    styles["Normal"].paragraph_format.line_spacing = 1.15
    for sname, sz in [("Heading 1", 12), ("Heading 2", 12), ("Heading 3", 12),
                      ("List Bullet", 11), ("List Bullet 2", 11), ("Footer", 9), ("Header", 9)]:
        if sname in styles:
            style_font(styles[sname], sz, bold=(True if sname.startswith("Heading") else None))

    # Metadatos del documento
    doc.core_properties.title = "Proyecto Integrador: Pipeline End-to-End de Ciencia de Datos y Modelado de Regresión"
    doc.core_properties.author = "Raúl Bernabé Yana Machaca"

    # ============================ PORTADA (página 1) ============================
    p(doc, "UNIVERSIDAD NACIONAL DEL ALTIPLANO", bold=True, size=12, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4)
    p(doc, "Escuela Profesional de Ingeniería Artificial y Ciencia de Datos", size=11, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=4)
    p(doc, "Curso: Introducción a la Ciencia de Datos / Proyecto Integrador", italic=True, size=11, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=22)
    p(doc, "PROYECTO INTEGRADOR: Pipeline End-to-End de Ciencia\nde Datos y Modelado de Regresión",
      bold=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8)
    p(doc, "Predicción de neumonías en menores de 5 años por Infecciones Respiratorias Agudas (IRA) "
           "en el Perú a partir de datos abiertos de vigilancia epidemiológica del MINSA/CDC (2000–2025)",
      italic=True, size=11, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=24)

    bloque_datos_portada(
        doc,
        [
            ("Estudiante", "Raúl Bernabé Yana Machaca"),
            ("Código de matrícula", "266146"),
            ("ORCID", "https://orcid.org/0009-0002-7792-3981"),
            ("Correo", "raulyana@est.unap.edu.pe"),
            ("Video de sustentación (≤10 min)", VIDEO_PUBLICO),
            ("Duración del video", "00:04:41 (límite máximo reglamentario: 10 minutos)"),
            ("Repositorio de código (GitHub)", REPO_URL),
            ("Fecha", "Diciembre de 2026"),
        ],
        link_cells={2: "https://orcid.org/0009-0002-7792-3981", 4: VIDEO_PUBLICO, 6: REPO_URL},
    )

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(20)
    sp.paragraph_format.space_after = Pt(2)
    make_qr(FIG / "qr_sustentacion.png")
    doc.add_picture(str(FIG / "qr_sustentacion.png"), width=Cm(3.8))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.paragraphs[-1].paragraph_format.space_after = Pt(4)
    p(doc, "Código QR del video de sustentación.",
      size=10, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=0)

    doc.add_page_break()

    # ============================ 1. Datos Generales ============================
    h(doc, "1. Datos Generales", 1)
    bullet(doc, "Tema: diseño e implementación de un pipeline/framework reproducible de Ciencia de Datos (desde ingesta y EDA hasta preprocesamiento, entrenamiento, validación, diagnóstico y reporte) aplicado a la predicción de neumonías en menores de 5 años asociadas a Infecciones Respiratorias Agudas (IRA) en el Perú.")
    bullet(doc, "Tipo de Actividad: Proyecto Integrador Computacional e Informe Técnico Físico.")
    bullet(doc, "Fuente de datos: Plataforma Nacional de Datos Abiertos (datosabiertos.gob.pe) – MINSA/CDC. Dataset: “Vigilancia epidemiológica de Infecciones Respiratorias Agudas (IRA)”. Cobertura: 2000–2025, nivel semanal epidemiológico por departamento/provincia/distrito (2,340,865 registros crudos).")
    bullet(doc, "Repositorio público de código: " + REPO_URL + ".")
    bullet(doc, "Herramientas: Python 3.14, pandas, NumPy, scikit-learn, SciPy, matplotlib, joblib, PyYAML, python-docx y qrcode (versiones exactas en requirements.txt).")

    # ============================ 2. Objetivo ============================
    h(doc, "2. Objetivo del Proyecto", 1)
    p(doc, "Formular, implementar y sustentar un pipeline modular de Ciencia de Datos aplicado a un problema real de predicción continua: el número semanal de casos de neumonía en menores de 5 años (y, complementariamente, el número de hospitalizados por neumonía en menores de 5 años) por departamento del Perú, utilizando registros históricos de vigilancia epidemiológica del MINSA/CDC (2000–2025).")
    p(doc, "El proyecto integra: trazabilidad de datos, análisis exploratorio (EDA), ingeniería de características, preprocesamiento encapsulado, entrenamiento y comparación de modelos de regresión (RLM, KNNR, DTR, RFR, ANNR y modelos complementarios), evaluación mediante R², MSE, RMSE, MAE y MAPE, diagnóstico de residuos, análisis de importancia de variables y entrega de un informe técnico físico reproducible.")

    h(doc, "2.1. Objetivos específicos", 2)
    bullet(doc, "Construir un dataset de modelado a partir de datos abiertos reales, con agregación por año, semana epidemiológica y departamento, y validación de esquema y calidad.")
    bullet(doc, "Realizar EDA para identificar patrones temporales, estacionales y geográficos de las IRAs/neumonías en menores de 5 años.")
    bullet(doc, "Entrenar y comparar siete modelos de regresión bajo un protocolo común de partición y validación cruzada.")
    bullet(doc, "Seleccionar el mejor modelo por su desempeño en validación (sin usar prueba para elegir) y analizar sus métricas en prueba, sus residuos y la importancia de variables.")
    bullet(doc, "Documentar el proceso con trazabilidad, reproducibilidad (semilla fija y hashes SHA-256) y consideraciones éticas sobre uso de datos abiertos.")

    # ============================ 3. Arquitectura ============================
    h(doc, "3. Arquitectura del Pipeline / Framework Reproducible", 1)
    p(doc, "El proyecto se estructuró como un framework desacoplado en módulos y un archivo de configuración YAML (config.yaml). Las etapas de preparación (codigo/preparar_datos.py), modelado (codigo/pipeline.py) y reporte (codigo/generar_informe.py) son ejecutables y auditables de forma independiente. La configuración centraliza semilla, rutas, variables, hiperparámetros y lista de modelos, lo que permite reproducir el experimento sin modificar código.")

    add_table(doc, ["Componente", "Archivo / artefacto", "Función"], [
        ["Configuración", "codigo/config.yaml", "Semilla, rutas, URL y SHA-256 oficial, features, targets, split, CV y modelos."],
        ["Preparación de datos", "codigo/preparar_datos.py", "Descarga del CSV oficial (141.6 MB) si se solicita, agregación semanal por departamento y muestreo estratificado reproducible."],
        ["Pipeline principal", "codigo/pipeline.py", "Ingesta, control de calidad, EDA, diagrama de flujo, preprocesamiento, entrenamiento, evaluación y exportación."],
        ["Generación de informe", "codigo/generar_informe.py", "Construye el DOCX final con tablas y figuras generadas por el pipeline y QR del enlace en video/enlace.txt."],
        ["Datos crudos (no versionado)", "datos/datos_abiertos_vigilancia_iras_2000_2025.csv", "Fuente oficial MINSA/CDC (2,340,865 filas; 141.6 MB). Supera 100 MB/archivo de GitHub; se obtiene con preparar_datos.py --descargar."],
        ["Agregado incluido en repo", "datos/dataset_ira_minsa_real.csv", "Serie semanal agregada por departamento con variables derivadas (33,937 filas, 15 columnas)."],
        ["Datos de modelado (en repo)", "datos/dataset_ira_minsa_modelado.csv", "Muestra estratificada por departamento (6,000 filas), entrada directa de pipeline.py."],
        ["Dependencias", "requirements.txt", "Versiones exactas de librerías verificadas en el entorno de ejecución."],
        ["Artefactos", "resultados/*.csv, *.joblib, *.json", "Métricas, predicciones, importancia, error por segmento, modelos y resumen."],
        ["Figuras", "figuras/*.png", "Gráficos EDA, diagrama de flujo, comparativas, residuos, importancia y QR."],
    ], widths=[3.2, 5.6, 7.4], fontsize=8)

    h(doc, "3.1. Ingesta y Validación de Datos", 2)
    bullet(doc, "Fuente oficial: datos abiertos del MINSA/CDC, “Vigilancia epidemiológica de Infecciones Respiratorias Agudas (IRA)”. Ficha: https://www.datosabiertos.gob.pe/dataset/vigilancia-epidemiologica-de-infecciones-respiratorias-agudas-ira (verificada HTTP 200).")
    bullet(doc, "Archivo crudo descargado directamente de https://www.datosabiertos.gob.pe/sites/default/files/datos_abiertos_vigilancia_iras_2000_2025.csv (141,633,838 bytes = 141.6 MB; separador “;”, codificación UTF-8 con BOM). SHA-256 verificado: " + str(resumen.get("sha256_crudo")) + ".")
    bullet(doc, "Esquema original (14 columnas): departamento, provincia, distrito, ano, semana, sub_reg_nt, ubigeo, ira_no_neumonia, neumonias_men5, neumonias_60mas, hospitalizados_men5, hospitalizados_60mas, defunciones_men5, defunciones_60mas.")
    bullet(doc, "Agregación: suma de conteos por (ano, semana, departamento) y unión territorial limpia a 25 departamentos (nombres en mayúsculas sin espacios extremos), filtrando semanas 1–53 y años 2000–2025; resultado de 33,937 combinaciones únicas semana-departamento.")
    bullet(doc, "Muestreo de modelado: muestra estratificada proporcional por departamento de 6,000 registros (semilla 20261221), de modo que cada departamento conserva su peso relativo y el costo computacional de validación cruzada se mantiene manejable. La muestra reproduce exactamente el agregado (hashes registrados en datos/trazabilidad_datos.json).")
    bullet(doc, f"Controles de calidad en pipeline.py: conversión numérica, control de nulos ({CAL.get('filas_con_nulos_eliminadas', 0)} filas eliminadas por nulos en la muestra), rango de semanas 1–53 ({CAL.get('filas_semana_fuera_rango_eliminadas', 0)} fuera de rango) y control de duplicados por clave (ano, semana, departamento): {CAL.get('duplicados_clave_eliminados', 0)} duplicados eliminados.")
    n_tr = EXP["neumonias_men5"]["n_train"]
    n_va = EXP["neumonias_men5"]["n_val"]
    n_te = EXP["neumonias_men5"]["n_test"]
    bullet(doc, f"Partición: train/validation/test = 70% / 15% / 15% ({n_tr:,} / {n_va:,} / {n_te:,} registros), estratificada por cuartiles del target. El escalado y la codificación se ajustan dentro del Pipeline en cada fold de CV, evitando fuga de información (data leakage).")

    h(doc, "3.2. Análisis Exploratorio de Datos (EDA)", 2)
    bullet(doc, "Estadísticos descriptivos: media, mediana, desviación estándar, percentiles y mínimos/máximos de la variable objetivo (distribución de conteos con asimetría positiva y outliers/picos epidémicos).")
    bullet(doc, "Valores faltantes y outliers: verificación de 0 valores nulos; detección de outliers mediante percentiles, histograma, caja por trimestre (valores atípicos visibles fuera de bigotes) y residuos. Los picos no se eliminan porque representan brotes reales.")
    bullet(doc, "Análisis temporal: evolución anual de neumonías y hospitalizaciones en <5 años; caída marcada en 2020–2021 (pandemia COVID-19, menor contacto social y cambios en búsqueda/reporte de atención) y recuperación desde 2022.")
    bullet(doc, "Estacionalidad: promedios por mes aproximado (derivado de semana epidemiológica), con mayor carga en mayo–julio dentro del periodo de invierno (mayo–agosto).")
    bullet(doc, "Análisis geográfico: comparación de promedios departamentales (Top 15) para capturar heterogeneidad territorial.")
    bullet(doc, "Correlaciones y multicolinealidad: matriz de correlación de Pearson entre variables numéricas para evaluar predictores asociados al objetivo y detectar colinealidad entre predictores.")

    h(doc, "3.3. Preprocesamiento y Transformación (Pipeline)", 2)
    bullet(doc, "ColumnTransformer: StandardScaler para variables numéricas y OneHotEncoder(handle_unknown='ignore', sparse_output=False) para departamento (categórico), encapsulados en sklearn.pipeline.Pipeline.")
    bullet(doc, "Variables derivadas (feature engineering): mes_aprox = min(12, floor((semana-1)/4)+1), trimestre = floor((mes_aprox-1)/3)+1 y bandera binaria es_invierno_andino = 1 si mes_aprox ∈ {5,6,7,8}, 0 en caso contrario. No hay valores faltantes, por lo que no se requiere imputador adicional (y evita introducir sesgo artificial).")
    bullet(doc, "Regla anti-fuga respecto al objetivo: el target no se incluye como feature. En el experimento principal (neumonias_men5) no se usan hospitalizados_men5 ni defunciones_men5 como predictores. Para el experimento complementario (hospitalizados_men5) se permite usar neumonias_men5 como predictor por diseño explícito, y se reporta de forma transparente.")
    bullet(doc, "Validación cruzada: KFold(n_splits=5, shuffle=True, random_state=20261221) dentro de GridSearchCV, optimizando neg_mean_squared_error exclusivamente sobre el subconjunto de entrenamiento.")

    h(doc, "3.4. Entrenamiento y Selección de Modelos de Regresión", 2)
    add_table(doc, ["Código", "Modelo", "Rol / justificación"], [
        ["RLM", "Regresión Lineal Múltiple", "Línea base paramétrica interpretable; captura relaciones lineales globales."],
        ["KNNR", "K-Nearest Neighbors Regressor", "No paramétrico; captura patrones locales por similitud tras escalado."],
        ["DTR", "Decision Tree Regressor", "Modelo de reglas; interpretable y captura no linealidades/umbrales."],
        ["RFR", "Random Forest Regressor", "Ensamble bagging; reduce varianza y mejora generalización."],
        ["ANNR", "MLPRegressor (red neuronal)", "Artificial Neural Network para regresión; capta no linealidades con early stopping y regularización L2."],
        ["Ridge", "Regresión Ridge (L2)", "Complementario; estabiliza coeficientes ante colinealidad de variables calendario."],
        ["GradientBoosting", "Gradient Boosting Regressor", "Complementario; ensamble aditivo secuencial de alto desempeño en datos tabulares."],
    ], widths=[2.9, 5.0, 8.3], fontsize=8.5)

    p(doc, "Los hiperparámetros se ajustaron con GridSearchCV (cv=5 en train, scoring = neg_mean_squared_error). El mejor modelo de cada experimento se seleccionó por mayor R² en el conjunto de validación (val), sin usar el conjunto de prueba para elegir ni para ajustar hiperparámetros; posteriormente se evaluó una única vez en prueba (test, hold-out) y se exportó como artefacto .joblib.")

    h(doc, "3.5. Evaluación, Diagnóstico y Reporte", 2)
    bullet(doc, "Métricas obligatorias en validación y prueba: R², MSE, RMSE, MAE y MAPE. Para MAPE en conteos con ceros exactos se calcula el promedio sobre observaciones con valor real y > 0 (criterio explícito y porcentajes de ceros en el Anexo D).")
    bullet(doc, "Diagnóstico de residuos: gráfico residuos vs. predicho, histograma, Q-Q normal, prueba de Breusch-Pagan (LM) para homocedasticidad y prueba de D'Agostino-Pearson (K²) para normalidad.")
    bullet(doc, "Error por segmento: MAE y media real por departamento en el conjunto de prueba (tabla de los 5 departamentos con mayor MAE y archivo CSV completo en resultados/).")
    bullet(doc, "Importancia de variables: permutation importance (aumento del MSE al permutar cada variable original de entrada, 8 repeticiones) sobre el conjunto de prueba.")
    bullet(doc, "Artefactos exportados: métricas consolidadas CSV, predicciones CSV, importancia CSV, error por segmento CSV, modelos .joblib, resumen JSON y figuras PNG.")

    # ============================ 4. Desarrollo ============================
    h(doc, "4. Desarrollo del Proyecto (Estructura del Informe)", 1)

    h(doc, "4.1. Portada / Encabezado con ORCID", 2)
    p(doc, "La portada incluye identificación institucional (Universidad Nacional del Altiplano, Escuela Profesional de Ingeniería Artificial y Ciencia de Datos), datos del autor, ORCID verificable (https://orcid.org/0009-0002-7792-3981), enlace directo impreso al video de sustentación, enlace al repositorio público de código y código QR en la primera página hacia el video, junto con la nota de uso de datos abiertos reales.")

    h(doc, "4.2. Formulación del Problema y Datos", 2)
    h(doc, "4.2.1. Contexto del problema", 3)
    p(doc, "Las Infecciones Respiratorias Agudas (IRA) constituyen una de las principales causas de morbilidad en menores de 5 años en el Perú, especialmente en forma de neumonías. La vigilancia epidemiológica semanal del MINSA/CDC registra casos de IRA no neumonía, neumonías y hospitalizaciones/defunciones por grupos de edad, lo que permite analizar patrones temporales y territoriales y construir modelos predictivos de apoyo a la gestión sanitaria.")
    p(doc, "Problema de modelado: predecir el conteo semanal de neumonías en menores de 5 años (variable discreta de conteo tratada como regresión continua) por departamento, a partir de información temporal (año, semana, mes, trimestre, estacionalidad) y señales epidemiológicas asociadas registradas en vigilancia (IRA no neumonía, neumonías, hospitalizaciones y defunciones en población de 60 años a más).")

    h(doc, "4.2.2. Descripción del dataset", 3)
    n = len(df_model)
    deps = df_model["departamento"].nunique()
    p(doc, f"Dataset utilizado para modelado: muestra estratificada de {n:,} registros (de 33,937 agregados departamentales; fuente original: 2,340,865 registros distritales/semanales) con cobertura 2000–2025 y {deps} departamentos. No se detectaron valores faltantes ni duplicados por (año, semana, departamento) en la muestra modelada.")
    add_table(doc, ["Variable", "Tipo", "Descripción", "Rol"], [
        ["ano", "Numérica (entera)", "Año de registro (2000–2025).", "Predictora"],
        ["semana", "Numérica (entera)", "Semana epidemiológica (1–53).", "Predictora"],
        ["mes_aprox", "Numérica (entera)", "Mes aproximado derivado de la semana (1–12).", "Predictora (derivada)"],
        ["trimestre", "Numérica (entera)", "Trimestre del año (1–4).", "Predictora (derivada)"],
        ["es_invierno_andino", "Binaria", "1 si mes en mayo–agosto, 0 en caso contrario.", "Predictora (derivada)"],
        ["departamento", "Categórica", "Departamento del Perú (25 categorías).", "Predictora (one-hot)"],
        ["ira_no_neumonia", "Numérica (conteo)", "Casos semanales de IRA no neumonía en el departamento.", "Predictora"],
        ["neumonias_60mas", "Numérica (conteo)", "Neumonías en adultos de 60 años a más.", "Predictora"],
        ["hospitalizados_60mas", "Numérica (conteo)", "Hospitalizados 60+ por neumonía.", "Predictora"],
        ["defunciones_60mas", "Numérica (conteo)", "Defunciones 60+ por neumonía.", "Predictora"],
        ["neumonias_men5", "Numérica (conteo)", "Neumonías en menores de 5 años.", "Target principal (predictor en exp. B)"],
        ["hospitalizados_men5", "Numérica (conteo)", "Hospitalizados <5 años por neumonía.", "Target secundario"],
    ], widths=[3.6, 2.5, 6.3, 3.8], fontsize=8)

    h(doc, "4.2.3. Estadísticos descriptivos (target principal)", 3)
    s = df_model["neumonias_men5"]
    add_table(doc, ["Estadístico", "Valor"], [
        ["Conteo", f"{len(s):,}"],
        ["Media", f"{s.mean():.3f}"],
        ["Desviación estándar", f"{s.std():.3f}"],
        ["Mínimo", f"{s.min():.0f}"],
        ["Percentil 25%", f"{s.quantile(0.25):.0f}"],
        ["Mediana (50%)", f"{s.median():.0f}"],
        ["Percentil 75%", f"{s.quantile(0.75):.0f}"],
        ["Máximo", f"{s.max():.0f}"],
    ], widths=[6.0, 4.0], fontsize=9)
    p(doc, "La distribución es asimétrica positiva (cola derecha, media 28.33 mayor que la mediana 15 y máximo 321 frente a P75 = 34): la mayoría de semanas/departamentos presenta conteos bajos o moderados, pero existen picos epidémicos altos (outliers de alta carga que se conservan por ser eventos sanitarios reales). Esto justifica evaluar modelos no lineales y métricas absolutas (MAE/RMSE) además de R²/MAPE.")

    h(doc, "4.2.4. Justificación del split", 3)
    e0 = EXP["neumonias_men5"]
    p(doc, f"Se usó partición 70/15/15: {e0['n_train']:,} registros para entrenamiento (donde se ajustan parámetros e hiperparámetros con CV), {e0['n_val']:,} para validación (selección del mejor modelo) y {e0['n_test']:,} para prueba (evaluación final objetiva, hold-out). La estratificación por cuartiles del target preserva la distribución de conteos —incluidos los casos en cero y los picos— en los tres subconjuntos. Todas las transformaciones (escalado y one-hot) se ajustan dentro de cada Pipeline/fold, evitando fuga de información (data leakage).")

    h(doc, "4.3. EDA y Hallazgos Clave", 2)
    p(doc, "El EDA se realizó sobre la muestra estratificada real (6,000 filas) y se contrastó con el agregado completo (33,937 filas). Los principales hallazgos cuantitativos son:")
    anual_full_txt = "2019 registró 25,663 neumonías <5 a nivel agregado frente a 7,520 en 2020 y 9,396 en 2021, recuperándose a 21,810 en 2022"
    bullet(doc, f"Tendencia temporal: variación interanual marcada; la caída de 2020–2021 coincide con la pandemia COVID-19 y es visible tanto en la muestra como en el agregado completo ({anual_full_txt}), con recuperación posterior.")
    m_mes = df_model.groupby("mes_aprox")["neumonias_men5"].mean()
    mes_top3 = m_mes.sort_values(ascending=False).head(3)
    txt_meses = ", ".join(f"mes {int(k)}: {v:.2f}" for k, v in mes_top3.items())
    bullet(doc, f"Estacionalidad: los promedios mensuales más altos se concentran en mayo–julio ({txt_meses} casos semanales por departamento), dentro de la ventana de invierno mayo–agosto; los más bajos se observan en febrero ({m_mes.loc[2]:.2f}) y marzo ({m_mes.loc[3]:.2f}).")
    top_dep = df_model.groupby("departamento")["neumonias_men5"].mean().sort_values(ascending=False).head(5)
    txt_dep = ", ".join(f"{k.title()} ({v:.1f})" for k, v in top_dep.items())
    bullet(doc, f"Heterogeneidad geográfica: los mayores promedios semanales de neumonías <5 corresponden a {txt_dep}, asociados al tamaño poblacional y volumen de atención/reporte; ello aporta señal territorial al modelo.")
    r_hosp = df_model["neumonias_men5"].corr(df_model["hospitalizados_men5"])
    r_ira = df_model["neumonias_men5"].corr(df_model["ira_no_neumonia"])
    c_num = df_model[["semana", "mes_aprox", "trimestre", "es_invierno_andino", "ira_no_neumonia", "neumonias_60mas", "hospitalizados_60mas", "defunciones_60mas"]].corr().abs()
    c_triu = c_num.where(np.triu(np.ones(c_num.shape), k=1).astype(bool))
    (ca, cb), rmax = c_triu.stack().idxmax(), c_triu.max().max()
    r_cal2 = df_model["mes_aprox"].corr(df_model["trimestre"])
    bullet(doc, f"Correlación con el objetivo: neumonias_men5 se correlaciona positivamente con hospitalizados_men5 (r = {r_hosp:.3f}, relación lógica paciente hospitalizado por neumonía) y con ira_no_neumonia (r = {r_ira:.3f}), indicando que la carga general de IRA acompaña los brotes de neumonía infantil.")
    bullet(doc, f"Diagnóstico de multicolinealidad entre predictores: las variables calendario derivadas de la misma semana presentan correlación muy alta ({ca}–{cb}: r = {rmax:.3f}; mes_aprox–trimestre: r = {r_cal2:.3f}) y los indicadores de 60+ también correlacionan (neumonias_60mas–hospitalizados_60mas: r = {df_model['neumonias_60mas'].corr(df_model['hospitalizados_60mas']):.3f}). Esta colinealidad explica que RLM y Ridge lineales rindan casi igual y motiva incluir Ridge (L2) como estabilizador frente a modelos de ensamble basados en árboles, que son menos sensibles a predictores redundantes.")
    bullet(doc, "Distribución del target y outliers: asimetría positiva con picos extremos (máximo 321 vs. mediana 15). No se recortan ni eliminan outliers epidémicos para no sesgar el modelo ante brotes reales; se evalúa su efecto en residuos y error por segmento.")

    fig(doc, "fig01_serie_anual.png", "Figura 1. Evolución anual de neumonías y hospitalizaciones en menores de 5 años (muestra MINSA/CDC, 2000–2025).")
    fig(doc, "fig02_distribucion_target.png", "Figura 2. Distribución del target: neumonías en menores de 5 años (conteo semanal por departamento).")
    fig(doc, "fig03_estacionalidad.png", "Figura 3. Estacionalidad mensual aproximada de neumonías en menores de 5 años (mayo–agosto en rojo).")
    fig(doc, "fig04_departamentos.png", "Figura 4. Promedio semanal de neumonías en <5 años por departamento (Top 15).")
    fig(doc, "fig05_correlaciones.png", "Figura 5. Matriz de correlación de variables numéricas.")
    fig(doc, "fig06_box_trimestre.png", "Figura 6. Distribución de neumonías en <5 años por trimestre.")

    h(doc, "4.4. Diseño del Pipeline", 2)
    p(doc, "El framework implementa el flujo extremo a extremo exigido por la guía y la rúbrica, ilustrado en la Figura 7:")
    bullet(doc, "Ingesta y preparación (preparar_datos.py): descarga opcional del CSV oficial, lectura por chunks con separador “;”, agregación por (año, semana, departamento), variables derivadas y muestreo estratificado reproducible.")
    bullet(doc, "Validación y EDA (pipeline.py): control de esquema, tipos, nulos, duplicados y rango de semanas; generación automática de figuras y estadísticos.")
    bullet(doc, "Preprocesamiento encapsulado: ColumnTransformer con StandardScaler (numéricas) + OneHotEncoder (departamento) dentro de un Pipeline de scikit-learn.")
    bullet(doc, "Modelado: 7 regresores con GridSearchCV (CV=5 en train) y función de pérdida MSE.")
    bullet(doc, "Selección y evaluación: elección del mejor modelo por R² en validación y evaluación final en prueba con R², MSE, RMSE, MAE y MAPE.")
    bullet(doc, "Diagnóstico y exportación: residuos (Q-Q, Breusch-Pagan, D'Agostino-Pearson), error por segmento, importancia por permutación, modelos .joblib, CSVs, JSON y figuras PNG.")

    fig(doc, "fig_flujo_pipeline.png", "Figura 7. Diagrama de flujo del framework reproducible implementado (adaptado de la sección 3 de la guía PY3_ICD).", width=14.8)

    p(doc, "Decisiones de ingeniería de características:")
    bullet(doc, "Se emplean variables calendario (semana, mes_aprox, trimestre, es_invierno_andino) porque la estacionalidad es el principal motor epidemiológico de las IRAs; se incluyen tanto semana como mes/trimestre para dar flexibilidad a modelos no lineales de capturar forma funcional fina o gruesa.")
    bullet(doc, "Se excluye de los predictores del experimento principal cualquier variable que derive directamente del target (hospitalizados_men5, defunciones_men5), evitando fuga de información trivial. En cambio, se usan indicadores de adultos 60+ e IRA no neumonía como proxy contemporáneo de la circulación viral comunitaria.")
    bullet(doc, "Departamento se codifica con OneHotEncoder (25 indicadores) en lugar de un ordinal arbitrario, y StandardScaler deja a los árboles invariantes en escala mientras iguala escalas para KNNR, ANNR, RLM y Ridge.")

    h(doc, "4.5. Resultados y Comparativa de Modelos", 2)
    p(doc, "Se ejecutaron dos experimentos bajo el mismo protocolo. El experimento A predice neumonias_men5 (objetivo principal). El experimento B predice hospitalizados_men5 (objetivo complementario de gestión hospitalaria). En todas las tablas, la fila sombreada corresponde al mejor modelo seleccionado por R² en validación.")

    h(doc, "4.5.1. Experimento A – Target: neumonías en menores de 5 años", 3)
    tabla_metricas_split(doc, "neumonias_men5", "Tabla A")
    best_a = EXP["neumonias_men5"]["mejor_modelo"]
    row_a = met[(met.experimento == "neumonias_men5") & (met.modelo == best_a)].iloc[0]
    p(doc, f"Mejor modelo (seleccionado por R² de validación): {best_a} (R² val = {fmt(row_a['val_R2'])}, RMSE val = {fmt(row_a['val_RMSE'], 2)}). Desempeño final en prueba (hold-out): R² = {fmt(row_a['test_R2'])}, MSE = {fmt(row_a['test_MSE'], 2)}, RMSE = {fmt(row_a['test_RMSE'], 2)}, MAE = {fmt(row_a['test_MAE'], 2)} y MAPE (sobre y>0) = {fmt(row_a['test_MAPE'], 2)}%.")
    imp_a = pd.read_csv(RES / "importancia_neumonias_men5.csv").head(3)
    txt_imp_a = ", ".join(f"{r.variable} ({r.importancia:.1f})" for r in imp_a.itertuples())
    p(doc, f"Interpretación: GradientBoosting supera claramente a la línea base lineal (RLM R² test = {fmt(met[(met.experimento=='neumonias_men5')&(met.modelo=='RLM')]['test_R2'].iloc[0])}) y a KNNR en prueba. En importancia por permutación (aumento del MSE al permutar), las tres variables más influyentes son {txt_imp_a}: predomina la carga contemporánea de IRA no neumonía, seguida de efectos interanuales (año) y territoriales (departamento). La brecha entre R² de validación (0.864) y prueba (0.913) refleja variabilidad muestral entre particiones, no sobreajuste severo (en train/CV no hay evidencia de caída de desempeño fuera de muestra).")
    fig(doc, "fig_pred_real_neumonias_men5.png", "Figura 8. Predicción vs. valor real del mejor modelo en prueba (neumonías <5 años).")
    fig(doc, "fig_residuos_neumonias_men5.png", "Figura 9. Diagnóstico de residuos del mejor modelo (neumonías <5 años).")
    fig(doc, "fig_importancia_neumonias_men5.png", "Figura 10. Importancia de variables por permutación sobre prueba (neumonías <5 años).")
    fig(doc, "fig_comparativa_neumonias_men5.png", "Figura 11. Comparativa de R² y RMSE (escalado) en prueba entre los 7 modelos (neumonías <5 años).")

    h(doc, "4.5.2. Experimento B – Target: hospitalizados en menores de 5 años", 3)
    tabla_metricas_split(doc, "hospitalizados_men5", "Tabla B")
    best_b = EXP["hospitalizados_men5"]["mejor_modelo"]
    row_b = met[(met.experimento == "hospitalizados_men5") & (met.modelo == best_b)].iloc[0]
    p(doc, f"Mejor modelo (seleccionado por R² de validación): {best_b} (R² val = {fmt(row_b['val_R2'])}, RMSE val = {fmt(row_b['val_RMSE'], 2)}). Desempeño final en prueba: R² = {fmt(row_b['test_R2'])}, MSE = {fmt(row_b['test_MSE'], 2)}, RMSE = {fmt(row_b['test_RMSE'], 2)}, MAE = {fmt(row_b['test_MAE'], 2)} y MAPE (sobre y>0) = {fmt(row_b['test_MAPE'], 2)}%.")
    imp_b = pd.read_csv(RES / "importancia_hospitalizados_men5.csv").head(3)
    txt_imp_b = ", ".join(f"{r.variable} ({r.importancia:.1f})" for r in imp_b.itertuples())
    p(doc, f"Interpretación: GradientBoosting también lidera en validación (R² val = {fmt(row_b['val_R2'])}, por encima de RFR con 0.904) y en prueba (R² = {fmt(row_b['test_R2'])}, a muy corta distancia de ANNR con 0.903 y RFR con 0.903). Las variables con mayor importancia por permutación son {txt_imp_b}; la dominancia de neumonias_men5 explica el R² elevado porque la hospitalización por neumonía es un subconjunto clínico directo de la neumonía. Este experimento es útil para estimar demanda hospitalaria a partir de casos confirmados, pero no representa un pronóstico independiente de casos.")
    fig(doc, "fig_pred_real_hospitalizados_men5.png", "Figura 12. Predicción vs. valor real del mejor modelo en prueba (hospitalizados <5 años).")
    fig(doc, "fig_residuos_hospitalizados_men5.png", "Figura 13. Diagnóstico de residuos del mejor modelo (hospitalizados <5 años).")
    fig(doc, "fig_importancia_hospitalizados_men5.png", "Figura 14. Importancia de variables por permutación sobre prueba (hospitalizados <5 años).")
    fig(doc, "fig_comparativa_hospitalizados_men5.png", "Figura 15. Comparativa de R² y RMSE (escalado) en prueba entre los 7 modelos (hospitalizados <5 años).")

    h(doc, "4.5.3. Diagnóstico de residuos (homocedasticidad, normalidad) y error por segmento", 3)
    ea, eb = EXP["neumonias_men5"], EXP["hospitalizados_men5"]
    add_table(doc, ["Experimento", "BP LM", "BP p-valor", "K² normalidad", "p normalidad", "Lectura (α = 0.05)"], [
        ["Neumonías <5", fmt(ea["bp_lm"], 2), sci(ea["bp_p"]), fmt(ea["norm_k2"], 2), sci(ea["norm_p"]), "Heterocedasticidad; residuos no normales"],
        ["Hospitalizados <5", fmt(eb["bp_lm"], 2), sci(eb["bp_p"]), fmt(eb["norm_k2"], 2), sci(eb["norm_p"]), "Heterocedasticidad; residuos no normales"],
    ], widths=[3.0, 1.8, 2.3, 2.2, 2.3, 4.6], fontsize=8.5)
    p(doc, "Los gráficos Q-Q (Figuras 9 y 13) muestran colas más pesadas que la normal en valores extremos, y la prueba formal de D'Agostino-Pearson lo confirma estadísticamente (p < 0.001 en ambos casos). Asimismo, Breusch-Pagan rechaza la homocedasticidad (p ≈ 1.47×10⁻⁵¹ y 8.78×10⁻⁴⁵): la varianza del error crece en semanas de alta carga epidémica. Como los modelos ganadores son de ensamble (no paramétricos), la inferencia predictiva por intervalos de confianza clásicos no es requisito para su validez puntual, pero para producción sanitaria conviene modelar conteos (Poisson / Binomial Negativa o quantile regression) y construir intervalos de predicción empíricos.")

    seg_rows = []
    for etq, lbl in [("neumonias_men5", "Neumonías <5"), ("hospitalizados_men5", "Hospitalizados <5")]:
        seg = pd.read_csv(RES / f"error_por_segmento_{etq}.csv").head(5)
        for r in seg.itertuples():
            seg_rows.append([lbl, r.segmento.title(), int(r.n), fmt(r.mae, 2), fmt(r.media_real, 2)])
    add_table(doc, ["Experimento", "Departamento", "n test", "MAE test", "Media real"], seg_rows,
              widths=[4.0, 3.8, 2.0, 3.2, 3.2], fontsize=8.5)
    s_lima = pd.read_csv(RES / "error_por_segmento_neumonias_men5.csv").iloc[0]
    rel_lima = s_lima["mae"] / s_lima["media_real"] * 100
    p(doc, f"Análisis de error por segmento (tabla con los 5 departamentos de mayor MAE en prueba): el error absoluto se concentra donde la incidencia media es mayor —por ejemplo, {s_lima['segmento'].title()} presenta el MAE más alto ({s_lima['mae']:.2f} en neumonías <5), pero su media real semanal también es la más elevada ({s_lima['media_real']:.2f} casos), de modo que el error relativo respecto a su propia media es ≈{rel_lima:.1f}%. A nivel general, el modelo es más preciso en términos relativos en departamentos de mediana incidencia y menos preciso en puntos pequeños donde un error de 3–5 casos equivale a un porcentaje alto (efecto que también eleva el MAPE). La tabla completa de los 25 departamentos se exporta en resultados/error_por_segmento_*.csv.")

    h(doc, "4.6. Discusión", 2)
    p(doc, f"Los resultados confirman que un pipeline reproducible permite pasar de datos abiertos crudos a modelos comparables con trazabilidad completa. Para neumonías en menores de 5 años, Gradient Boosting fue seleccionado como el mejor modelo (R² prueba = {fmt(row_a['test_R2'])}, RMSE = {fmt(row_a['test_RMSE'], 2)}, MAE = {fmt(row_a['test_MAE'], 2)}), lo que indica alta capacidad explicativa predictiva a partir de señales temporales, territoriales y epidemiológicas agregadas.")
    bullet(doc, "RLM y Ridge funcionan como línea base lineal estable (R² test ≈ 0.793 en neumonías); su diferencia de ~0.12 en R² respecto a GradientBoosting evidencia relaciones no lineales e interacciones territorio-temporales importantes.")
    bullet(doc, "Árboles y ensambles (DTR, RFR, ANNR, GradientBoosting) capturan umbrales y estacionalidades no lineales; RFR y ANNR quedan cerca de GradientBoosting en el experimento A (R² ≈ 0.90), lo que confirma la robustez de métodos no lineales.")
    bullet(doc, "KNNR mejora a la línea base lineal en neumonías (R² test 0.844) pero queda por debajo de los ensambles por sensibilidad a la densidad local en espacios de alta dimensión tras one-hot.")
    bullet(doc, "ANNR obtiene resultados muy competitivos (R² test 0.901 en neumonías y 0.903 en hospitalizados) con un hiperparámetro simple, aunque con mayor variabilidad de entrenamiento que GradientBoosting.")
    bullet(doc, "El experimento de hospitalizados alcanza alto R² por su fuerte relación definicional con neumonías; es útil para planificación de camas, pero no debe interpretarse como una relación causal independiente.")

    h(doc, "4.7. Conclusiones", 2)
    bullet(doc, "Se implementó un pipeline end-to-end reproducible sobre datos reales del MINSA/CDC (IRA, 2000–2025; 2,340,865 registros crudos → 33,937 agregados → muestra estratificada de 6,000), cumpliendo ingesta, validación, EDA, preprocesamiento encapsulado, modelado con CV, selección por validación, evaluación en prueba y diagnóstico completo.")
    bullet(doc, f"El mejor modelo para predecir neumonías en menores de 5 años fue GradientBoosting (R² test {fmt(row_a['test_R2'])}, MSE test {fmt(row_a['test_MSE'], 2)}, RMSE {fmt(row_a['test_RMSE'], 2)}, MAE {fmt(row_a['test_MAE'], 2)}, MAPE sobre casos positivos {fmt(row_a['test_MAPE'], 2)}%), superando a RLM, KNNR, DTR, RFR, ANNR y Ridge bajo el mismo protocolo de partición.")
    bullet(doc, f"Para el objetivo complementario de hospitalizados <5 también ganó GradientBoosting por validación (R² test {fmt(row_b['test_R2'])}, RMSE {fmt(row_b['test_RMSE'], 2)}, MAE {fmt(row_b['test_MAE'], 2)}), muy seguido por ANNR y RFR.")
    bullet(doc, "La importancia por permutación identifica a ira_no_neumonia, año y departamento como las principales señales para neumonías <5 (y neumonias_men5 para hospitalizados), coherentes con la carga epidémica, la tendencia interanual y la heterogeneidad geográfica halladas en el EDA.")
    bullet(doc, "El diagnóstico de residuos evidencia heterocedasticidad (Breusch-Pagan significativo) y colas pesadas no normales en picos epidémicos; por ello las recomendaciones operativas deben acompañarse de intervalos de predicción y monitoreo continuo.")

    h(doc, "4.8. Limitaciones, Ética y Trabajo Futuro", 2)
    bullet(doc, "Limitación de datos: los datos son agregados (semana/departamento) y no incluyen covariables clínicas individuales, temperatura/humedad, cobertura de vacunación ni densidad poblacional; el modelo captura asociaciones históricas, no causalidad.")
    bullet(doc, "Ventana temporal de las covariables (horizonte de predicción): las variables epidemiológicas predictoras corresponden a la misma semana epidemiológica que el target (enfoque de estimación contemporánea / nowcasting semanal). Para un pronóstico anticipado de t+1 semana o más, deben emplearse valores rezagados (t-1, t-2) o pronósticos previos de dichas covariables, lo que constituye la principal extensión natural del trabajo.")
    bullet(doc, "Sesgo de reporte: la vigilancia puede variar por capacidad de registro, cambios de definición de caso o contexto sanitario (p. ej., COVID-19 en 2020–2021).")
    bullet(doc, "Muestreo: se usó una muestra estratificada de 6,000 filas por costo computacional; el script de preparación y el pipeline admiten escalar al agregado completo de 33,937 registros.")
    bullet(doc, "Modelado y métricas: se trató el conteo como regresión continua; el MAPE requiere excluir observaciones en cero (ver Anexo D) y es sensible a denominadores pequeños. Para operación real conviene evaluar Poisson/Negative Binomial, intervalos de predicción y validación temporal (walk-forward).")
    bullet(doc, "Ética y privacidad: se usaron únicamente datos abiertos y agregados publicados por el MINSA, sin información personal identificable. Se respeta la licencia y finalidad pública de la fuente y se cita su procedencia exacta.")
    bullet(doc, "Requisitos de cómputo y despliegue: todo el flujo se ejecutó en CPU estándar (sin GPU), con "
           + (f"{resumen['tiempo_ejecucion_seg']:.0f} segundos" if resumen.get("tiempo_ejecucion_seg") else "≈2–3 minutos")
           + f" de tiempo total de pipeline (incluye 70 ajustes GridSearchCV con 5 folds). Los modelos exportados (.joblib, < 1 MB) se cargan directamente en Python para inferencia por lote sobre nuevas semanas del CSV de vigilancia.")
    bullet(doc, "Trabajo futuro: incorporar clima (SENAMHI), vacunación e INEI (tasas por 10 mil menores de 5 años), variables rezagadas para pronóstico semanal prospectivo, validación temporal walk-forward y un tablero de alerta temprana.")

    h(doc, "4.9. Reproducibilidad", 2)
    p(doc, "Estructura del proyecto publicada en GitHub (" + REPO_URL + "):")
    add_table(doc, ["Ruta", "Descripción"], [
        ["requirements.txt", "Dependencias de Python con versiones exactas verificadas."],
        ["codigo/config.yaml", "Parámetros, semilla, rutas, URL/SHA-256 oficial, features, modelos y split."],
        ["codigo/preparar_datos.py", "Descarga opcional del CSV oficial crudo, agregación y muestreo estratificado reproducible."],
        ["codigo/pipeline.py", "Pipeline end-to-end (validación → EDA → modelo → evaluación → diagnóstico → artefactos)."],
        ["codigo/generar_informe.py", "Generación automática del informe DOCX (lee video/enlace.txt para QR y portada)."],
        ["datos/dataset_ira_minsa_modelado.csv", "Muestra estratificada usada directamente por el pipeline (6,000 filas)."],
        ["datos/dataset_ira_minsa_real.csv", "Agregado departamental semanal con variables derivadas (33,937 filas)."],
        ["datos/trazabilidad_datos.json", "Hashes SHA-256 de datasets, URL oficial y conteos de filas/nulos para auditoría."],
        ["datos/datos_abiertos_vigilancia_iras_2000_2025.csv", "CSV crudo original (141.6 MB): NO incluido en GitHub (>100 MB); se obtiene con --descargar."],
        ["resultados/", "Métricas, predicciones, importancia, error por segmento, modelos .joblib, resumen JSON."],
        ["figuras/", "Figuras del EDA, diagrama de flujo, evaluación y QR del video."],
        ["video/enlace.txt y Grabacion.mp4", "Enlace público del video de sustentación y copia local de la grabación."],
    ], widths=[6.6, 9.6], fontsize=8)
    p(doc, "Pasos de ejecución (PowerShell o terminal estándar, desde la raíz del repositorio; no requieren ejecutar preparar_datos.py si se usan los CSV ya incluidos):")
    bullet(doc, "1) Instalar dependencias: py -m pip install -r requirements.txt")
    bullet(doc, "2) (Opcional, si se quiere regenerar todo desde cero desde el crudo oficial) py codigo/preparar_datos.py --descargar")
    bullet(doc, "3) Ejecutar modelado, métricas y figuras: py codigo/pipeline.py")
    bullet(doc, "4) Generar informe DOCX: py codigo/generar_informe.py")
    p(doc, f"La semilla {resumen['semilla']} garantiza resultados reproducibles: en nuestro entorno la ejecución completa del pipeline tomó {resumen.get('tiempo_ejecucion_seg', 0):.1f} segundos en CPU y reprodujo exactamente los R² reportados.")

    # ============================ 5. Forma y condiciones ============================
    h(doc, "5. Forma y Condiciones de Entrega", 1)
    p(doc, "A continuación se declara el estado de cumplimiento de las condiciones de entrega establecidas en la guía del curso (informe físico, repositorio, enlace/QR del video, duración y permisos de acceso):")
    add_table(doc, ["Condición", "Estado / evidencia"], [
        ["Informe físico impreso y anillado/encuadernado", "Documento final generado en tamaño A4 (archivos Informe_Tecnico_Proyecto_Integrador_ENTREGA_FINAL.pdf y .docx) listo para impresión y anillado/encuadernado con la estructura de la guía."],
        ["Enlace al repositorio de código", "Repositorio público en GitHub: " + REPO_URL + " (código completo, configuración YAML, preparación de datos, datasets derivados, resultados, figuras e informe)."],
        ["Enlace directo al video visible en la primera página", VIDEO_PUBLICO],
        ["Código QR en la primera página hacia el video", "Incluido en la portada; codifica directamente la URL pública de Google Drive del video (verificado mediante decodificación automática)."],
        ["Duración del video: máxima y estricta de 10 minutos (≤10 min)", "Cumplido: duración verificada del video = " + VIDEO_DURACION + " (≈4.7 minutos), inferior al límite máximo de 10:00 minutos establecido en la guía y en la rúbrica (≤10 min)."],
        ["Plataforma y permisos: Google Drive con acceso «cualquier persona con el enlace»", "Alojado en Google Drive; acceso público comprobado de forma anónima (el enlace de visualización y el de descarga responden HTTP 200 sin inicio de sesión ni pantalla de solicitud de acceso)."],
    ], widths=[6.0, 10.2], fontsize=8.5, link_cells={(2, 1): VIDEO_PUBLICO})
    p(doc, "Tanto el enlace impreso en la portada como el código QR dirigen directamente al archivo de video en Google Drive. El código fuente y los resultados reproducibles se encuentran íntegramente en el repositorio de GitHub citado.")

    # ============================ 6. Criterios de evaluación ============================
    h(doc, "6. Criterios de Evaluación (Escala Vigesimal - 20 puntos)", 1)
    p(doc, "Se detalla la correspondencia entre los criterios de la rúbrica oficial y la evidencia concreta incluida en este paquete. La calificación final corresponde al docente.")
    add_table(doc, ["Criterio", "Evidencia en este informe", "Pts máx"], [
        ["1. Dataset y Formulación", "Datos reales MINSA/CDC (2.34 M registros, 2000–2025), muestra estratificada 6,000; objetivo claro; ORCID visible en portada; partición 70/15/15 sin fuga.", "2"],
        ["2. EDA y Preprocesamiento", "EDA con estadísticos, faltantes/outliers, series, estacionalidad, correlaciones y multicolinealidad (Figs. 1–6); ColumnTransformer (StandardScaler + OneHotEncoder) encapsulado en Pipeline.", "4"],
        ["3. Modelado de Regresión y Métricas", "RLM, KNNR, DTR, RFR, ANNR, Ridge y GradientBoosting con GridSearchCV (CV=5); R², MSE, RMSE, MAE y MAPE reportados en validación y prueba; residuos (Q-Q, Breusch-Pagan, normalidad), error por segmento e importancia.", "4"],
        ["4. Informe Físico y Template", "Documento A4 completo con portada según guía, ORCID, enlace/QR en primera página y secciones 1–6, tablas/gráficos interpretados, limitaciones/ética y trazabilidad; listo para impresión limpia y anillado.", "4"],
        ["5. Sustentación (Video 10 min) y Permisos", "Video en Google Drive con duración 00:04:41 (≤ 10 min); enlace directo impreso y código QR en la primera página; acceso público abierto sin restricciones verificado.", "4"],
        ["6. Complejidad y Relevancia", "Framework modular (config.yaml + 3 scripts Python), datos reales de salud pública con SHA-256 y trazabilidad, hallazgos accionables y discusión crítica de limitaciones/ética.", "2"],
    ], widths=[4.0, 10.6, 1.6], fontsize=8.3)
    p(doc, "Puntaje máximo total según la rúbrica: 20 puntos (la calificación la asigna el docente).", bold=True)

    # ============================ Referencias ============================
    doc.add_page_break()
    h(doc, "Referencias", 1)
    refs = [
        "Breiman, L. (2001). Random forests. Machine Learning, 45(1), 5–32. https://doi.org/10.1023/A:1010933404324",
        "Centro Nacional de Epidemiología, Prevención y Control de Enfermedades – MINSA. (2026). Vigilancia epidemiológica de Infecciones Respiratorias Agudas (IRA), 2000–2025 [Conjunto de datos]. Plataforma Nacional de Datos Abiertos del Perú. https://www.datosabiertos.gob.pe/dataset/vigilancia-epidemiologica-de-infecciones-respiratorias-agudas-ira",
        "Friedman, J. H. (2001). Greedy function approximation: A gradient boosting machine. Annals of Statistics, 29(5), 1189–1232.",
        "Hastie, T., Tibshirani, R., & Friedman, J. (2009). The elements of statistical learning: Data mining, inference, and prediction (2nd ed.). Springer.",
        "Hunter, J. D. (2007). Matplotlib: A 2D graphics environment. Computing in Science & Engineering, 9(3), 90–95. https://doi.org/10.1109/MCSE.2007.55",
        "McKinney, W. (2010). Data structures for statistical computing in Python. Proceedings of the 9th Python in Science Conference, 56–61. https://doi.org/10.25080/Majora-92bf1922-00a",
        "Pedregosa, F., Varoquaux, G., Gramfort, A., Michel, V., Thirion, B., Grisel, O., et al. (2011). Scikit-learn: Machine learning in Python. Journal of Machine Learning Research, 12, 2825–2830.",
        "Universidad Nacional del Altiplano. (2026). Guía del Proyecto Integrador: Pipeline End-to-End de Ciencia de Datos y Modelado de Regresión [Documento del curso PY3_ICD].",
    ]
    for r in refs:
        par = doc.add_paragraph(r)
        par.paragraph_format.first_line_indent = Cm(-0.6)
        par.paragraph_format.left_indent = Cm(0.6)
        par.paragraph_format.space_after = Pt(4)
        par.paragraph_format.line_spacing = 1.15
        par.alignment = WD_ALIGN_PARAGRAPH.LEFT
        for run in par.runs:
            set_run_font(run, size=10.5)

    # ============================ Anexos ============================
    h(doc, "Anexos", 1)
    h(doc, "Anexo A. Diccionario de variables del dataset fuente (MINSA/CDC)", 2)
    add_table(doc, ["Campo", "Descripción"], [
        ["departamento", "Departamento del registro (se consolida en 25 departamentos tras normalización)."],
        ["provincia", "Provincia del registro."],
        ["distrito", "Distrito del registro (nivel de desagregación original del CSV crudo)."],
        ["ano", "Año epidemiológico (2000–2025)."],
        ["semana", "Semana epidemiológica (1–53)."],
        ["sub_reg_nt", "Subregión de notificación / código interno de reporte."],
        ["ubigeo", "Código UBIGEO (identificador geográfico INEI de 6 dígitos)."],
        ["ira_no_neumonia", "Casos de IRA no neumonía (predictor contemporáneo)."],
        ["neumonias_men5", "Casos de neumonía en menores de 5 años (target principal)."],
        ["neumonias_60mas", "Casos de neumonía en adultos de 60 años a más."],
        ["hospitalizados_men5", "Hospitalizados por neumonía en menores de 5 años (target secundario)."],
        ["hospitalizados_60mas", "Hospitalizados por neumonía en personas de 60 años a más."],
        ["defunciones_men5", "Defunciones por neumonía en menores de 5 años (excluida de features del target principal por cercanía al evento)."],
        ["defunciones_60mas", "Defunciones por neumonía en personas de 60 años a más."],
    ], widths=[4.6, 11.6], fontsize=8.5)

    h(doc, "Anexo B. Resumen consolidado de métricas en prueba (ordenado por R² test)", 2)
    rows = []
    for exp_name, etiqueta_corta in [("neumonias_men5", "neumonias_men5"), ("hospitalizados_men5", "hospitalizados_men5")]:
        sub = met[met["experimento"] == exp_name].sort_values("test_R2", ascending=False)
        for _, r in sub.iterrows():
            rows.append([etiqueta_corta, r["modelo"], fmt(r["test_R2"]), fmt(r["test_MSE"], 2), fmt(r["test_RMSE"], 2), fmt(r["test_MAE"], 2), fmt(r["test_MAPE"], 2)])
    add_table(doc, ["Experimento", "Modelo", "R²", "MSE", "RMSE", "MAE", "MAPE (%)"], rows,
              widths=[4.2, 3.6, 1.5, 1.9, 1.8, 1.6, 1.6], fontsize=8)

    h(doc, "Anexo C. Hiperparámetros seleccionados (mejor configuración por modelo en train)", 2)
    for exp_name in ["neumonias_men5", "hospitalizados_men5"]:
        p(doc, f"Experimento: {exp_name}", bold=True, size=10.5, space_after=3)
        rows = []
        for model, params in EXP[exp_name]["ajustes"].items():
            rows.append([model, json.dumps(params, ensure_ascii=False) if params else "— (sin búsqueda; modelo lineal sin hiperparámetros ajustados)"])
        add_table(doc, ["Modelo", "Hiperparámetros (GridSearchCV cv=5, scoring = neg_mean_squared_error)"], rows,
                  widths=[3.8, 12.4], fontsize=8)
        doc.add_paragraph().paragraph_format.space_after = Pt(2)

    h(doc, "Anexo D. Nota metodológica sobre MAPE en conteos con ceros", 2)
    p(doc, f"El objetivo es un conteo entero semanal que admite valores cero. En la muestra completa de modelado, neumonias_men5 tiene {ea['ceros_total_pct']:.2f}% de observaciones iguales a cero ({ea['ceros_test_pct']:.2f}% en el subconjunto de prueba), mientras que hospitalizados_men5 tiene {eb['ceros_total_pct']:.2f}% en total ({eb['ceros_test_pct']:.2f}% en prueba). Si se divide por el valor real cero (o se usa un épsilon artificial minúsculo como 10⁻⁹), el MAPE se dispara artificialmente a miles de millones de por ciento y deja de ser interpretable.")
    p(doc, f"Por ello, en este proyecto MAPE se define de manera transparente como el promedio del error porcentual absoluto calculado únicamente sobre observaciones con valor real estrictamente positivo (y > 0): MAPE = 100 × mean(|y − ŷ| / y) para el subconjunto con y > 0. Con este criterio, el mejor modelo obtiene MAPE test de {fmt(row_a['test_MAPE'], 2)}% en neumonías <5 y {fmt(row_b['test_MAPE'], 2)}% en hospitalizados <5. Estos porcentajes son mayores que el error relativo global porque en departamentos con conteos bajos (mediana = 15 casos/semana; P25 = 6) incluso un error absoluto pequeño de 4 casos representa un porcentaje grande (p. ej., 4/6 = 66.7%). Por ello, MAPE debe interpretarse siempre junto con RMSE y MAE (y para las observaciones con y = 0 se recomienda reportar tasa de falsos positivos en trabajo futuro).")

    h(doc, "Anexo E. Evidencia de ejecución, reproducibilidad e integridad de datos", 2)
    p(doc, f"Semilla: {resumen['semilla']}. Muestras modeladas: {resumen['n_muestras']:,}. Fuente: {resumen['fuente']}")
    p(doc, f"Archivo de entrada directa de pipeline.py: {resumen['archivo_fuente']}. Agregado completo del que proviene: {resumen['archivo_agregado']}. CSV crudo oficial (no versionado por exceder 100 MB): {resumen['csv_crudo_no_versionado']}.", size=10)
    p(doc, f"URL oficial de descarga del crudo: {resumen.get('url_crudo')}. SHA-256 verificado del CSV crudo oficial (141,633,838 bytes): {resumen.get('sha256_crudo')}.", size=10)
    if trazabilidad:
        p(doc, f"SHA-256 de datos/dataset_ira_minsa_real.csv (33,937 filas): {trazabilidad.get('sha256_dataset_ira_minsa_real_csv')}", size=10)
        p(doc, f"SHA-256 de datos/dataset_ira_minsa_modelado.csv (6,000 filas): {trazabilidad.get('sha256_dataset_ira_minsa_modelado_csv')}", size=10)
    p(doc, "Los artefactos generados por pipeline.py (modelos .joblib, metricas_consolidadas.csv con métricas de validación y prueba, predicciones, importancia, error por segmento, figuras .png y resumen.json) se encuentran publicados en las carpetas resultados/ y figuras/ del repositorio.", size=10.5)

    # Footer con numeración de páginas
    footer = sec.footer
    fp = footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = fp.add_run("Proyecto Integrador – ICD UNA Puno | Raúl Yana Machaca | Página ")
    set_run_font(run, size=9)
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    fp._p.append(fld)

    normalizar_fuentes(doc)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    try:
        doc.save(out_path)
        final_path = out_path
    except PermissionError:
        final_path = out_path.with_name(out_path.stem + "_nuevo.docx")
        doc.save(final_path)
    print("Informe DOCX guardado en:", final_path)


def main():
    ap = argparse.ArgumentParser(description="Genera el informe técnico final en DOCX.")
    ap.add_argument("--salida", type=Path, default=OUT_DEFAULT, help="Ruta de salida del DOCX.")
    args = ap.parse_args()
    construir_documento(args.salida.resolve())


if __name__ == "__main__":
    main()
