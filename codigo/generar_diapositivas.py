# -*- coding: utf-8 -*-
"""Diapositivas visuales de sustentacion + guion completo en notas del orador."""
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

BASE = Path(__file__).resolve().parents[1]
OUTDIR = BASE / "video"
FIG = BASE / "figuras"
OUTDIR.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------- paleta
NAVY = RGBColor(0x0F, 0x2A, 0x43)
BLUE = RGBColor(0x1F, 0x4E, 0x79)
BLUE_L = RGBColor(0xD9, 0xE8, 0xF5)
TEAL = RGBColor(0x2A, 0x9E, 0x8F)
TEAL_L = RGBColor(0xD9, 0xF2, 0xEE)
ORANGE = RGBColor(0xE0, 0x8E, 0x0B)
ORANGE_L = RGBColor(0xFD, 0xEF, 0xD9)
RED = RGBColor(0xC0, 0x39, 0x2B)
RED_L = RGBColor(0xFD, 0xE9, 0xE7)
GRAY = RGBColor(0x5A, 0x6A, 0x7A)
LIGHT = RGBColor(0xF4, 0xF7, 0xFA)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

SLIDES = [
    ("1. Presentación", 65,
     "Buenos días. Soy Raúl Bernabé Yana Machaca, estudiante de Ingeniería de Inteligencia Artificial "
     "y Ciencia de Datos de la Universidad Nacional del Altiplano. Presento el proyecto integrador: "
     "un pipeline de extremo a extremo de ciencia de datos y modelado de regresión, aplicado al análisis "
     "del conocimiento y la actitud materna frente a infecciones respiratorias agudas en menores de "
     "cinco años. Mi código de matrícula es 266146 y mi ORCID es cero, cero, cero nueve, guion, cero, "
     "cero, cero dos, guion, siete, siete, nueve, dos, guion, tres, nueve, ocho, uno."),

    ("2. El problema y el antecedente", 65,
     "Las infecciones respiratorias agudas son la principal causa de mortalidad infantil. La Organización "
     "Mundial de la Salud estima 4,3 millones de muertes al año en menores de cinco años, lo que representa "
     "el 30 por ciento de las muertes infantiles en ese grupo. Como antecedente tomo el trabajo de Neyra "
     "García, del año 2024, una investigación correlacional sobre el conocimiento y la actitud de madres "
     "en consultorios externos de pediatría de Lima. Debo aclarar que ese documento es una propuesta: no "
     "contiene resultados ejecutados ni gráficos de campo. Por eso yo no presento datos recolectados en "
     "ningún hospital."),

    ("3. Objetivo y decisión metodológica", 70,
     "El objetivo fue formular, implementar y sustentar un pipeline modular de ciencia de datos con "
     "predicción continua. Como no cuento con base de datos primaria, adapté el trabajo en dos partes. "
     "Primero, utilicé datos reales y verificables del Ministerio de Salud sobre episodios de infecciones "
     "respiratorias agudas entre 2020 y 2025. Segundo, generé un conjunto de datos sintético con semilla "
     "fija, calibrado con proporciones publicadas en los antecedentes. Cada cifra del informe aparece "
     "rotulada como fuente secundaria o como simulación académica."),

    ("4. Arquitectura del pipeline", 80,
     "El framework tiene cinco etapas. Uno: ingesta y validación, con esquema de columnas, tipos de datos "
     "y partición estricta en entrenamiento, validación y prueba, para evitar fuga de información. Dos: "
     "análisis exploratorio, con estadísticos descriptivos, distribución, valores faltantes, atípicos "
     "y correlaciones. Tres: preprocesamiento dentro de un ColumnTransformer, con escalamiento y "
     "codificación de categóricas. Cuatro: entrenamiento con siete modelos de regresión y validación "
     "cruzada de cinco pliegues. Cinco: evaluación con R cuadrado, MSE, RMSE, MAE y MAPE, análisis de "
     "residuos e importancia de variables."),

    ("5. Variables y análisis exploratorio", 70,
     "El instrumento de referencia tiene 41 ítems: 32 de conocimiento, organizados en prevención, "
     "manifestaciones clínicas, factores de riesgo y complicaciones; y 9 de actitud, en las dimensiones "
     "cognitiva, conductual y afectiva. La variable objetivo principal es el puntaje de conocimiento, "
     "en escala de 0 a 8, y la complementaria es el puntaje de actitud, de 0 a 9. En el análisis "
     "exploratorio mostré la serie real del Ministerio de Salud y las distribuciones simuladas, siempre "
     "con la etiqueta de simulación académica visible en cada figura."),

    ("6. Modelos y métricas", 70,
     "Comparé los cinco modelos obligatorios: regresión lineal múltiple, K vecinos más cercanos, árbol "
     "de decisión, bosque aleatorio y red neuronal MLP. Añadí Ridge y Gradient Boosting como modelos "
     "complementarios para contrastar sesgo y varianza. Todos se ajustaron con validación cruzada y "
     "búsqueda de hiperparámetros. Las métricas obligatorias se reportaron en validación y en prueba: "
     "R cuadrado, error cuadrático medio, raíz del error cuadrático medio, error absoluto medio y error "
     "absoluto porcentual medio."),

    ("7. Resultados ilustrativos", 75,
     "Los resultados que voy a mostrar son ejemplos ilustrativos del funcionamiento del pipeline, no "
     "hallazgos empíricos. Para el puntaje de conocimiento, el mejor modelo fue Ridge, con R cuadrado "
     "de 0,301 y RMSE de 1,337 en prueba. Para el puntaje de actitud, Ridge alcanzó R cuadrado de 0,429 "
     "y RMSE de 1,283. Entre los cinco modelos obligatorios, la regresión lineal múltiple obtuvo los "
     "mejores resultados. También verifiqué homocedasticidad con la prueba de Breusch-Pagan y analicé "
     "el error por segmentos según nivel de escolaridad."),

    ("8. Limitaciones, ética y cierre", 70,
     "La limitación principal es la ausencia de datos primarios. En ningún momento presenté la simulación "
     "como evidencia real. La ética del trabajo se resume en tres principios: autonomía, beneficencia y "
     "justicia; además, el ORCID de la tesis se cita como fuente y no se adopta como propio. Como trabajo "
     "futuro recomiendo gestionar un convenio con la institución de salud para obtener datos anonimizados "
     "reales. El informe físico, el código y los gráficos están disponibles en la carpeta del proyecto. "
     "Muchas gracias."),
]

# ---------------------------------------------------------------- helpers
prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]


def rect(slide, x, y, w, h, fill, line=None, kind=MSO_SHAPE.RECTANGLE, radius=0.12):
    sh = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid(); sh.fill.fore_color.rgb = fill
    if line is None:
        sh.line.fill.background()
    else:
        sh.line.color.rgb = line; sh.line.width = Pt(1.2)
    if kind == MSO_SHAPE.ROUNDED_RECTANGLE:
        try:
            sh.adjustments[0] = radius
        except Exception:
            pass
    try:
        sh.shadow.inherit = False
    except Exception:
        pass
    return sh


def txt(slide, x, y, w, h, text, size=18, bold=False, color=NAVY,
        align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, italic=False, font="Calibri"):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Inches(0.02)
    tf.margin_top = tf.margin_bottom = Inches(0.02)
    for i, line in enumerate(text.split("\n")):
        par = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        par.text = line
        par.alignment = align
        par.space_after = Pt(4)
        for r in par.runs:
            r.font.size = Pt(size); r.font.bold = bold; r.font.italic = italic
            r.font.color.rgb = color; r.font.name = font
    return box


def bullets(slide, x, y, w, h, items, size=16, color=NAVY, gap=8):
    box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = box.text_frame; tf.word_wrap = True
    for i, item in enumerate(items):
        par = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        par.text = "•  " + item
        par.space_after = Pt(gap)
        for r in par.runs:
            r.font.size = Pt(size); r.font.color.rgb = color; r.font.name = "Calibri"
    return box


def image_fit(slide, path, x, y, w, h):
    iw, ih = Image.open(path).size
    r = iw / ih
    if r > w / h:
        nw, nh = w, w / r
    else:
        nh, nw = h, h * r
    return slide.shapes.add_picture(
        str(path), Inches(x + (w - nw) / 2), Inches(y + (h - nh) / 2),
        width=Inches(nw), height=Inches(nh))


def header(slide, kicker, title):
    rect(slide, 0, 0, 13.333, 7.5, LIGHT)
    rect(slide, 0, 0, 13.333, 1.18, NAVY)
    rect(slide, 0, 1.18, 13.333, 0.07, TEAL)
    txt(slide, 0.65, 0.12, 11.5, 0.3, kicker.upper(), 11, True, RGBColor(0x8E, 0xD6, 0xCE))
    txt(slide, 0.65, 0.42, 12.0, 0.62, title, 25, True, WHITE)


def footer(slide, i):
    txt(slide, 0.65, 7.02, 10.8, 0.3,
        "Raúl Bernabé Yana Machaca  ·  Código 266146  ·  ORCID 0009-0002-7792-3981", 10, False, GRAY)
    txt(slide, 11.6, 7.02, 1.1, 0.3, f"{i} / 8", 10, True, BLUE, PP_ALIGN.RIGHT)


def card(slide, x, y, w, h, title, body, accent=BLUE, fill=WHITE, tsize=17, bsize=13):
    rect(slide, x, y, w, h, fill, RGBColor(0xD8, 0xE1, 0xE9), MSO_SHAPE.ROUNDED_RECTANGLE)
    rect(slide, x, y, 0.09, h, accent)
    txt(slide, x + 0.28, y + 0.18, w - 0.5, 0.45, title, tsize, True, accent)
    txt(slide, x + 0.28, y + 0.72, w - 0.5, h - 0.85, body, bsize, False, NAVY)


def stat(slide, x, y, w, h, number, label, color=BLUE):
    rect(slide, x, y, w, h, WHITE, RGBColor(0xD8, 0xE1, 0xE9), MSO_SHAPE.ROUNDED_RECTANGLE)
    txt(slide, x + 0.15, y + 0.12, w - 0.3, 0.75, number, 34, True, color, PP_ALIGN.CENTER)
    txt(slide, x + 0.15, y + 0.92, w - 0.3, h - 1.0, label, 12, False, GRAY, PP_ALIGN.CENTER)


def chip(slide, x, y, w, h, text, color=BLUE, fill=BLUE_L, size=13):
    rect(slide, x, y, w, h, fill, None, MSO_SHAPE.ROUNDED_RECTANGLE, 0.25)
    txt(slide, x + 0.08, y + 0.04, w - 0.16, h - 0.08, text, size, True, color, PP_ALIGN.CENTER)


def banner(slide, y, text, fill=ORANGE_L, color=RED, h=0.62):
    rect(slide, 0.65, y, 12.0, h, fill, None, MSO_SHAPE.ROUNDED_RECTANGLE)
    txt(slide, 0.9, y + 0.08, 11.5, h - 0.12, text, 12.5, True, color)


# ---------------------------------------------------------------- diapositivas
# 1 — Portada
s = prs.slides.add_slide(BLANK)
rect(s, 0, 0, 13.333, 7.5, NAVY)
rect(s, 8.9, 0, 4.433, 7.5, BLUE)
rect(s, 0, 6.75, 13.333, 0.75, TEAL)
txt(s, 0.8, 0.7, 11.5, 0.4, "UNIVERSIDAD NACIONAL DEL ALTIPLANO", 14, True,
    RGBColor(0x8E, 0xD6, 0xCE))
txt(s, 0.8, 1.25, 11.7, 1.8, "PROYECTO INTEGRADOR\nPipeline End-to-End de Ciencia de Datos\ny Modelado de Regresión",
    32, True, WHITE)
txt(s, 0.8, 3.25, 11.0, 0.9,
    "Aplicado al conocimiento y actitud materna frente a infecciones\nrespiratorias agudas en menores de 5 años",
    17, False, RGBColor(0xD9, 0xE8, 0xF5))
rect(s, 0.8, 4.4, 7.6, 1.85, WHITE, None, MSO_SHAPE.ROUNDED_RECTANGLE)
txt(s, 1.1, 4.6, 7.0, 1.5,
    "Raúl Bernabé Yana Machaca   ·   Código 266146\n"
    "Ingeniería de Inteligencia Artificial y Ciencia de Datos\n"
    "ORCID: 0009-0002-7792-3981   ·   raulyana@est.unap.edu.pe",
    14, False, NAVY)
for j, (lab, col) in enumerate([("Ingesta", TEAL), ("EDA", TEAL), ("Pipeline", TEAL),
                                ("Modelos", TEAL), ("Métricas", TEAL)]):
    y = 1.0 + j * 1.05
    rect(s, 9.6, y, 3.0, 0.72, col, None, MSO_SHAPE.ROUNDED_RECTANGLE, 0.2)
    txt(s, 9.7, y + 0.12, 2.8, 0.5, lab, 15, True, WHITE, PP_ALIGN.CENTER)
txt(s, 0.8, 6.9, 11.8, 0.4, "Escuela Profesional de Ingeniería Artificial y Ciencia de Datos  ·  Puno, 2026",
    12, False, WHITE)

# 2 — Problema
s = prs.slides.add_slide(BLANK)
header(s, "01 · El problema", "Infecciones respiratorias agudas en menores de 5 años")
stat(s, 0.7, 1.55, 3.7, 2.05, "4,3 M", "muertes infantiles al año\n(OMS, fuente secundaria)", BLUE)
stat(s, 4.6, 1.55, 3.7, 2.05, "30 %", "de la mortalidad infantil\nen menores de 5 años", TEAL)
image_fit(s, FIG / "fig01_episodios_minsa.png", 8.6, 1.5, 4.1, 2.2)
txt(s, 8.7, 3.72, 4.0, 0.5, "Serie real del CDC-MINSA (2020–2025)", 10.5, False, GRAY)
card(s, 0.7, 3.95, 7.6, 2.0, "Antecedente directo",
     "Neyra García (2024): estudio correlacional sobre conocimiento y actitud materna.\n"
     "Es una PROPUESTA: no contiene resultados ejecutados ni gráficos de campo.", TEAL, WHITE, 17, 13)
card(s, 8.6, 4.05, 4.1, 1.9, "Decisión",
     "No presento datos de hospital: no se dispone de base primaria.", ORANGE, ORANGE_L, 16, 12.5)
footer(s, 2)

# 3 — Objetivo / estrategia
s = prs.slides.add_slide(BLANK)
header(s, "02 · Objetivo y estrategia", "Un pipeline modular sin inventar datos")
txt(s, 0.7, 1.5, 12.0, 0.7,
    "Formular, implementar y sustentar un pipeline reproducible de regresión "
    "(RLM, KNNR, DTR, RFR, ANNR y complementarios).", 17, False, NAVY)
card(s, 0.7, 2.35, 5.85, 3.1, "FUENTE REAL · SECUNDARIA",
     "· Series del CDC-MINSA (2020–2025).\n"
     "· Cifras epidemiológicas citadas en la tesis.\n"
     "· Se citan con su fuente, nunca como propias.", BLUE, BLUE_L, 18, 15)
card(s, 6.85, 2.35, 5.85, 3.1, "DATASET SINTÉTICO · ROTULADO",
     "· 240 registros con semilla 20261221.\n"
     "· Calibrado con proporciones publicadas.\n"
     "· Cada gráfico dice «SIMULACIÓN ACADÉMICA».", ORANGE, ORANGE_L, 18, 15)
banner(s, 5.8, "INTEGRIDAD: ninguna cifra se presenta como evidencia empírica recolectada por el estudiante.",
       RED_L, RED, 0.7)
footer(s, 3)

# 4 — Arquitectura
s = prs.slides.add_slide(BLANK)
header(s, "03 · Arquitectura", "Framework reproducible en 5 etapas")
image_fit(s, FIG / "fig_flujo_pipeline.png", 1.25, 1.45, 10.85, 5.4)
txt(s, 0.7, 6.72, 12.0, 0.3,
    "Configuración en YAML · preprocesamiento dentro del Pipeline · partición 70/15/15 sin data leakage",
    11.5, False, GRAY, PP_ALIGN.CENTER)
footer(s, 4)

# 5 — Variables y EDA
s = prs.slides.add_slide(BLANK)
header(s, "04 · Variables y EDA", "Instrumento de 41 ítems y dos objetivos continuos")
image_fit(s, FIG / "fig03_dimensiones.png", 0.7, 1.5, 5.85, 3.25)
image_fit(s, FIG / "fig05_actitud.png", 6.85, 1.5, 5.85, 3.25)
txt(s, 0.7, 4.72, 12.0, 0.35, "Figuras generadas por el pipeline — SIMULACIÓN ACADÉMICA (no datos observados)",
    10.5, True, RED, PP_ALIGN.CENTER)
chip(s, 0.7, 5.25, 2.85, 0.62, "Prevención (1–8)", BLUE, BLUE_L, 12.5)
chip(s, 3.7, 5.25, 3.4, 0.62, "Manifestaciones (9–16)", BLUE, BLUE_L, 12.5)
chip(s, 7.25, 5.25, 2.85, 0.62, "Factores (17–24)", BLUE, BLUE_L, 12.5)
chip(s, 10.25, 5.25, 2.45, 0.62, "Complicaciones", BLUE, BLUE_L, 11.5)
txt(s, 0.7, 6.1, 12.0, 0.6,
    "Objetivo A: score_conocimiento (0–8, promedio de 4 dimensiones)     ·     "
    "Objetivo B: score_actitud (0–9, 3 dimensiones: cognitiva, conductual y afectiva)",
    13, True, NAVY, PP_ALIGN.CENTER)
footer(s, 5)

# 6 — Modelos y métricas
s = prs.slides.add_slide(BLANK)
header(s, "05 · Modelado", "Siete modelos, validación cruzada y cinco métricas")
txt(s, 0.7, 1.45, 12.0, 0.4, "MODELOS OBLIGATORIOS", 13, True, BLUE)
for j, lab in enumerate(["RLM", "KNNR", "DTR", "RFR", "ANNR"]):
    chip(s, 0.7 + j * 2.45, 1.9, 2.25, 0.75, lab, BLUE, BLUE_L, 16)
txt(s, 0.7, 2.9, 12.0, 0.4, "COMPLEMENTARIOS", 13, True, TEAL)
chip(s, 0.7, 3.35, 3.4, 0.75, "Ridge (L2)", TEAL, TEAL_L, 16)
chip(s, 4.3, 3.35, 4.6, 0.75, "Gradient Boosting", TEAL, TEAL_L, 16)
rect(s, 9.2, 3.35, 3.5, 0.75, NAVY, None, MSO_SHAPE.ROUNDED_RECTANGLE, 0.2)
txt(s, 9.3, 3.5, 3.3, 0.5, "CV k-fold (k = 5)", 14, True, WHITE, PP_ALIGN.CENTER)
card(s, 0.7, 4.45, 12.0, 1.85, "Evaluación en validación y prueba",
     "R²  ·  MSE  ·  RMSE  ·  MAE  ·  MAPE      |      Análisis de residuos, homocedasticidad, "
     "errores por segmento e importancia de variables.", NAVY, WHITE, 18, 15)
footer(s, 6)

# 7 — Resultados
s = prs.slides.add_slide(BLANK)
header(s, "06 · Resultados", "Comparativa de modelos (ejemplo ilustrativo)")
banner(s, 1.45, "ADVERTENCIA: valores calculados sobre datos SIMULADOS. No son hallazgos empíricos.",
       RED_L, RED, 0.55)
image_fit(s, FIG / "fig_comparativa_conocimiento.png", 0.7, 2.15, 5.9, 2.6)
image_fit(s, FIG / "fig_comparativa_actitud.png", 6.85, 2.15, 5.9, 2.6)
txt(s, 0.7, 4.75, 12.0, 0.35, "Mejor modelo global en ambos experimentos: Ridge", 15, True, NAVY, PP_ALIGN.CENTER)
stat(s, 1.5, 5.25, 4.6, 1.5, "R² = 0,301", "Conocimiento · RMSE = 1,337", BLUE)
stat(s, 8.2, 5.25, 4.6, 1.5, "R² = 0,429", "Actitud · RMSE = 1,283", TEAL)
footer(s, 7)

# 8 — Cierre
s = prs.slides.add_slide(BLANK)
header(s, "07 · Cierre", "Limitaciones, ética y trabajo futuro")
card(s, 0.7, 1.55, 5.85, 2.05, "LIMITACIÓN PRINCIPAL",
     "Sin base de datos primaria ni acceso a registros hospitalarios. "
     "La simulación nunca se presentó como evidencia real.", ORANGE, ORANGE_L, 17, 13.5)
card(s, 6.85, 1.55, 5.85, 2.05, "TRABAJO FUTURO",
     "Convenio con la institución de salud para datos anonimizados reales "
     "y validación del instrumento.", TEAL, TEAL_L, 17, 13.5)
chip(s, 0.7, 3.95, 3.85, 0.8, "Autonomía", BLUE, BLUE_L, 16)
chip(s, 4.75, 3.95, 3.85, 0.8, "Beneficencia", BLUE, BLUE_L, 16)
chip(s, 8.8, 3.95, 3.85, 0.8, "Justicia", BLUE, BLUE_L, 16)
rect(s, 0.7, 5.1, 12.0, 1.35, NAVY, None, MSO_SHAPE.ROUNDED_RECTANGLE)
txt(s, 0.9, 5.35, 11.6, 0.9, "MUCHAS GRACIAS", 30, True, WHITE, PP_ALIGN.CENTER)
footer(s, 8)

# Notas: guion completo para leer
for i, (titulo, segundos, texto) in enumerate(SLIDES, 1):
    prs.slides[i - 1].notes_slide.notes_text_frame.text = texto

pptx_path = OUTDIR / "Diapositivas_Sustentacion.pptx"
try:
    prs.save(pptx_path)
except PermissionError:
    # El archivo esta abierto en PowerPoint: se guarda una version nueva.
    pptx_path = OUTDIR / "Diapositivas_Sustentacion_v2.pptx"
    prs.save(pptx_path)

total = sum(seg for _, seg, _ in SLIDES)
md = ["# Guion para el video de sustentación (≤ 10 min)", "",
      "Lee el texto de cada diapositiva. El guion completo también está en las notas del orador del PPTX.",
      f"Tiempo total estimado: **{total // 60} min {total % 60} s**.", "",
      "> No improvisar cifras: todo número mencionado es fuente secundaria o simulación rotulada.", ""]
for i, (titulo, segundos, texto) in enumerate(SLIDES, 1):
    md += [f"## Diapositiva {i} — {titulo}  (~{segundos} s)", "", texto, ""]
md += ["---", "", f"**Tiempo total: {total // 60} min {total % 60} s**", "",
       "Después de grabar: pegar el enlace en la portada del DOCX y reemplazar el QR."]
(OUTDIR / "guion_video.md").write_text("\n".join(md), encoding="utf-8")

print("PPTX:", pptx_path)
print("Slides:", len(prs.slides))
print("Guion:", OUTDIR / "guion_video.md")
print("Duracion estimada:", f"{total // 60} min {total % 60} s")
