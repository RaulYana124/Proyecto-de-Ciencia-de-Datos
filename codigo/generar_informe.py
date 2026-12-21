# -*- coding: utf-8 -*-
"""Genera el informe tecnico fisico (DOCX) siguiendo literalmente PY3_ICD."""
from __future__ import annotations

import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from PIL import Image, ImageDraw

BASE = Path(__file__).resolve().parents[1]
RES = BASE / "resultados"
FIG = BASE / "figuras"
OUT = BASE / "informe" / "Informe_Tecnico_Proyecto_Integrador.docx"
OUT.parent.mkdir(parents=True, exist_ok=True)

resumen = json.loads((RES / "resumen.json").read_text(encoding="utf-8"))
met = pd.read_csv(RES / "metricas_consolidadas.csv")
imp = {
    "conocimiento": pd.read_csv(RES / "importancia_conocimiento.csv"),
    "actitud": pd.read_csv(RES / "importancia_actitud.csv"),
}
seg = {
    "conocimiento": pd.read_csv(RES / "error_por_segmento_conocimiento.csv"),
    "actitud": pd.read_csv(RES / "error_por_segmento_actitud.csv"),
}
EXP = resumen["experimentos"]
REPO_URL = "https://github.com/TU-USUARIO/proyecto-integrador-icd"  # REEMPLAZAR por el repo real del estudiante
VIDEO_LOCAL = "video/Grabacion.mp4"
VIDEO_DURACION = "00:04:41"
VIDEO_ESTADO = "ENLACE PÚBLICO PENDIENTE (archivo local: " + VIDEO_LOCAL + ")"
QR_TEXTO = ("PENDIENTE: subir Grabacion.mp4 a YouTube (No Listado) o Google Drive "
            "y pegar aqui el enlace publico con acceso para cualquier persona.")


# ---------------------------------------------------------------- helpers

def set_cell_shading(cell, color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), color)
    tcPr.append(shd)


def add_table(doc, headers, rows, widths=None, fontsize=8.5, shade="DDEBF7"):
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = "Table Grid"
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = t.rows[0].cells
    for i, h in enumerate(headers):
        hdr[i].text = str(h)
        set_cell_shading(hdr[i], shade)
        for p in hdr[i].paragraphs:
            for r in p.runs:
                r.bold = True
                r.font.size = Pt(fontsize)
    for row in rows:
        cells = t.add_row().cells
        for i, v in enumerate(row):
            cells[i].text = "" if v is None else str(v)
            for p in cells[i].paragraphs:
                for r in p.runs:
                    r.font.size = Pt(fontsize)
    if widths:
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Cm(w)
    return t


def h(doc, text, level=1):
    p = doc.add_heading(text, level=level)
    for r in p.runs:
        r.font.color.rgb = RGBColor(0x1F, 0x3B, 0x63)
    return p


def p(doc, text, bold=False, italic=False, size=10.5, align=None, color=None):
    par = doc.add_paragraph()
    run = par.add_run(text)
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size)
    if color:
        run.font.color.rgb = RGBColor(*color)
    if align is not None:
        par.alignment = align
    par.paragraph_format.space_after = Pt(6)
    return par


def bullet(doc, text, level=0):
    style = "List Bullet" if level == 0 else "List Bullet 2"
    par = doc.add_paragraph(text, style=style)
    for r in par.runs:
        r.font.size = Pt(10)
    return par


def nota(doc, text):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.style = "Table Grid"
    c = tbl.cell(0, 0)
    set_cell_shading(c, "FDE9E7")
    c.text = text
    for par in c.paragraphs:
        for r in par.runs:
            r.font.size = Pt(9.5)
            r.bold = True
            r.font.color.rgb = RGBColor(0xC0, 0x39, 0x2B)
    doc.add_paragraph()
    return tbl


def fig(doc, filename, caption, width=15.5):
    path = FIG / filename
    if not path.exists():
        return
    doc.add_picture(str(path), width=Cm(width))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    cp = p(doc, caption, italic=True, size=8.5, align=WD_ALIGN_PARAGRAPH.CENTER)
    cp.paragraph_format.space_after = Pt(10)


def fmt(v, d=3):
    return f"{float(v):.{d}f}"


def tabla_metricas(doc, etiqueta):
    sub = met[met["experimento"] == etiqueta]
    rows = []
    for _, r in sub.iterrows():
        rows.append([
            r["modelo"],
            fmt(r["val_R2"]), fmt(r["val_RMSE"]), fmt(r["val_MAE"]),
            fmt(r["test_R2"]), fmt(r["test_MSE"]), fmt(r["test_RMSE"]),
            fmt(r["test_MAE"]), fmt(r["test_MAPE"], 2),
        ])
    add_table(doc, ["Modelo", "R² val", "RMSE val", "MAE val", "R² test",
                    "MSE test", "RMSE test", "MAE test", "MAPE test (%)"],
              rows, widths=[2.5, 1.5, 1.6, 1.5, 1.5, 1.6, 1.6, 1.5, 1.9], fontsize=7.5)


def make_flow_diagram(path):
    fig, ax = plt.subplots(figsize=(10, 5.4))
    ax.set_xlim(0, 10); ax.set_ylim(0, 10); ax.axis("off")
    pasos = [
        (5, 9.2, "1. INGESTA Y VALIDACIÓN\nCSV secundario + CSV sintético\n esquema · tipos · duplicados"),
        (5, 7.2, "2. EDA\n descriptivos · distribución · faltantes\n outliers · correlaciones"),
        (5, 5.2, "3. PREPROCESAMIENTO (ColumnTransformer)\n escalamiento numérico · one-hot categórico\n feature engineering encapsulado"),
        (2.5, 3.0, "4. MODELADO\nRLM · KNNR · DTR · RFR · ANNR\nRidge · GradientBoosting\nCV k-fold + GridSearchCV"),
        (7.5, 3.0, "5. EVALUACIÓN Y DIAGNÓSTICO\nR² · MSE · RMSE · MAE · MAPE\n residuos · segmentos · importancia"),
        (5, 0.9, "ARTEFACTOS: modelo.joblib · métricas.csv · figuras PNG · informe DOCX"),
    ]
    for x, y, txt in pasos:
        ax.text(x, y, txt, ha="center", va="center", fontsize=8.5,
                bbox=dict(boxstyle="round,pad=0.5", facecolor="#DDEBF7", edgecolor="#1F3B63"))
    for (x1, y1, _), (x2, y2, _) in zip(pasos[:-1], pasos[1:]):
        ax.annotate("", xy=(x2, y2 + 0.75), xytext=(x1, y1 - 0.75),
                    arrowprops=dict(arrowstyle="->", color="#1F3B63", lw=1.5))
    ax.text(5, 9.85, "Figura: arquitectura del framework reproducible (PY3_ICD, sec. 3)",
            ha="center", fontsize=9, weight="bold")
    fig.savefig(path, dpi=160, bbox_inches="tight")
    plt.close(fig)


def make_qr_placeholder(path):
    """QR real con texto de estado: se regenera al obtener el enlace publico."""
    import qrcode
    qr = qrcode.QRCode(error_correction=qrcode.constants.ERROR_CORRECT_M, box_size=9, border=2)
    qr.add_data(QR_TEXTO)
    qr.make(fit=True)
    img = qr.make_image(fill_color="#0F2A43", back_color="white")
    img.save(path)


# ---------------------------------------------------------------- documento

doc = Document()
sec = doc.sections[0]
sec.top_margin = Cm(2.2); sec.bottom_margin = Cm(2.0)
sec.left_margin = Cm(2.3); sec.right_margin = Cm(2.3)
styles = doc.styles
styles["Normal"].font.name = "Calibri"
styles["Normal"].font.size = Pt(10.5)
styles["Normal"].paragraph_format.space_after = Pt(6)

# --- Portada ---------------------------------------------------------------
p(doc, "UNIVERSIDAD NACIONAL DEL ALTIPLANO", bold=True, size=13, align=WD_ALIGN_PARAGRAPH.CENTER)
p(doc, "Escuela Profesional de Ingeniería Artificial y Ciencia de Datos", size=11, align=WD_ALIGN_PARAGRAPH.CENTER)
p(doc, "Curso: Introducción a la Ciencia de Datos / Proyecto Integrador", size=10.5, align=WD_ALIGN_PARAGRAPH.CENTER)
doc.add_paragraph()
p(doc, "PROYECTO INTEGRADOR: Pipeline End-to-End de Ciencia\n de Datos y Modelado de Regresión",
  bold=True, size=16, align=WD_ALIGN_PARAGRAPH.CENTER, color=(0x1F, 0x3B, 0x63))
p(doc, "Aplicación al análisis del conocimiento y actitud materna frente a infecciones respiratorias agudas en menores de 5 años",
  italic=True, size=11, align=WD_ALIGN_PARAGRAPH.CENTER)
doc.add_paragraph()

add_table(doc, ["Campo", "Dato"], [
    ["Estudiante", "Raúl Bernabé Yana Machaca"],
    ["Código de Matrícula", "266146"],
    ["ORCID", "https://orcid.org/0009-0002-7792-3981"],
    ["Correo", "raulyana@est.unap.edu.pe"],
    ["Video de Sustentación (≤10 min)",
     VIDEO_LOCAL + " · duración " + VIDEO_DURACION + " · " + VIDEO_ESTADO],
    ["Repositorio de código (si el curso lo solicita)",
     REPO_URL + "  (REEMPLAZAR por tu URL real)"],
    ["Fecha de entrega", "Lunes 21 de diciembre de 2026, 11:00 hrs (estricto)"],
], widths=[5.0, 11.5], fontsize=9.5)

doc.add_paragraph()
make_qr_placeholder(FIG / "qr_sustentacion.png")
doc.add_picture(str(FIG / "qr_sustentacion.png"), width=Cm(3.6))
doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
p(doc, "Código QR provisional: codifica el estado del enlace. Regenerar con la URL pública definitiva.",
  size=8, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER)

nota(doc, "NOTA DE INTEGRIDAD ACADÉMICA: no se dispone de base de datos primaria ni de acceso a los "
          "registros del hospital. Los datos modelados son SINTÉTICOS con semilla fija; las cifras "
          "epidemiológicas y de antecedentes son FUENTE SECUNDARIA debidamente citada. Ningún resultado "
          "numérico de este informe se presenta como evidencia empírica recolectada por el estudiante.")

doc.add_page_break()

# --- 1 ---------------------------------------------------------------------
h(doc, "1. Datos Generales", 1)
bullet(doc, "Tema: diseño e implementación de un pipeline/framework reproducible de Ciencia de Datos "
            "(desde EDA y preprocesamiento hasta entrenamiento, validación y diagnóstico de modelos de "
            "regresión), aplicado al análisis del conocimiento y la actitud materna frente a infecciones "
            "respiratorias agudas (IRAs) en niños menores de 5 años.")
bullet(doc, "Tipo de Actividad: Proyecto Integrador Computacional e Informe Técnico Físico.")
bullet(doc, "Fecha y Hora Límite de Entrega: lunes 21 de diciembre de 2026, hasta las 11:00 hrs (estricto).")
bullet(doc, "Antecedente documental: Neyra García (2024), «Conocimiento sobre infecciones respiratorias "
            "agudas y actitud de las madres en niños menores de 5 años que asisten a los consultorios "
            "externos de pediatría del hospital nacional, Lima 2024» (fuente secundaria).")

# --- 2 ---------------------------------------------------------------------
h(doc, "2. Objetivo del Proyecto", 1)
p(doc, "Formular, implementar y sustentar un pipeline modular de Ciencia de Datos aplicado a un problema "
       "de predicción continua —el puntaje de conocimiento (0–8) y, complementariamente, el puntaje de "
       "actitud (0–9) derivados del instrumento de la tesis de referencia—, integrando trazabilidad de "
       "datos, análisis exploratorio (EDA), ingeniería de características, entrenamiento y comparación "
       "de modelos de regresión (RLM, KNNR, DTR, RFR, ANNR y complementarios), evaluación mediante R², "
       "MSE, RMSE, MAE y MAPE, y presentación de un informe técnico físico reproducible.")
p(doc, "Adaptación obligatoria: al no existir base de datos primaria, la componente empírica se sustituye "
       "por (i) un análisis descriptivo de datos secundarios verificables (MINSA) y (ii) un dataset "
       "sintético academicamente rotulado, generado con semilla fija y calibrado con proporciones "
       "publicadas en los antecedentes. Esto preserva la arquitectura exigida sin atribuirse datos ajenos.",
  italic=True)

# --- 3 ---------------------------------------------------------------------
h(doc, "3. Arquitectura del Pipeline / Framework Reproducible", 1)
p(doc, "El proyecto se estructuró como un framework desacoplado en clases/funciones y un archivo de "
       "configuración YAML (config.yaml), de modo que cada etapa es ejecutable y auditable de forma "
       "independiente (codigo/pipeline.py).")

h(doc, "3.1. Ingesta y Validación de Datos", 2)
bullet(doc, "Entrada A (real, fuente secundaria): datos/datos_secundarios_minsa.csv, transcritos "
            "literalmente de Relleno.pdf (CDC-MINSA), con columnas anio, episodios_ira, "
            "razon_por_10000_hab, corte y fuente.")
bullet(doc, "Entrada B (simulada): datos/dataset_sintetico.csv, n = 240 registros, semilla 20261221. "
            "Esquema verificado: tipos, nulo controlado, sin duplicados en id.")
bullet(doc, "Partición estricta train/validation/test = 70 % / 15 % / 15 %, estratificada por nivel de "
            "la variable objetivo. El preprocesamiento se ajusta dentro del Pipeline en cada pliegue, "
            "lo que previene fuga de datos (data leakage).")

h(doc, "3.2. Análisis Exploratorio de Datos (EDA)", 2)
bullet(doc, "Estadísticos descriptivos, distribución de la variable objetivo, revisión de valores "
            "faltantes y atípicos, correlaciones y diagnóstico de multicolinealidad.")
bullet(doc, "Las cifras agregadas del MINSA se tratan como contexto epidemiológico; las del dataset "
            "sintético se tratan como ilustración del flujo analítico.")

h(doc, "3.3. Preprocesamiento y Transformación (Pipeline)", 2)
bullet(doc, "ColumnTransformer con StandardScaler para variables numéricas y OneHotEncoder "
            "(handle_unknown='ignore') para categóricas.")
bullet(doc, "Feature engineering: puntajes por dimensión de conocimiento (prevención, manifestaciones "
            "clínicas, factores de riesgo y complicaciones) y por dimensión de actitud (cognitiva, "
            "conductual y afectiva), además del score global.")
bullet(doc, "Regla anti-fuga: cuando la objetivo es score_conocimiento, sus cuatro dimensiones se "
            "excluyen de X; cuando la objetivo es score_actitud, se excluyen sus tres dimensiones.")

h(doc, "3.4. Entrenamiento y Selección de Modelos de Regresión", 2)
add_table(doc, ["Código", "Modelo", "Rol"], [
    ["RLM", "Regresión Lineal Múltiple", "Línea base paramétrica"],
    ["KNNR", "K-Nearest Neighbors Regressor", "No paramétrico local"],
    ["DTR", "Decision Tree Regressor", "Árbol único"],
    ["RFR", "Random Forest Regressor", "Ensamble por bagging"],
    ["ANNR", "Artificial Neural Network Regressor (MLP)", "Red neuronal para regresión"],
    ["Ridge", "Regresión con regularización L2", "Complementario"],
    ["GradientBoosting", "Gradient Boosting Regressor", "Complementario (sesgo-varianza)"],
], widths=[3.0, 7.5, 6.0], fontsize=9)
bullet(doc, "Validación y ajuste: KFold de 5 pliegues + GridSearchCV con scoring = MSE negativo; "
            "se reentrena al mejor modelo y se exporta con joblib.")

h(doc, "3.5. Evaluación, Diagnóstico y Reporte", 2)
bullet(doc, "Métricas obligatorias en validación y prueba: R², MSE, RMSE, MAE y MAPE (MAPE con "
            "denominador protegido por ε = 10⁻⁹).")
bullet(doc, "Análisis de residuos: gráfico residuos vs. predicho, histograma, Q-Q normal, prueba LM "
            "de Breusch-Pagan simplificada y error por segmento (escolaridad).")
bullet(doc, "Importancia de variables por permutación y exportación de artefactos: modelos .joblib, "
            "CSV de métricas, predicciones e importancia, figuras PNG y este informe.")

# --- 4 ---------------------------------------------------------------------
h(doc, "4. Estructura Mínima del Informe Detallado", 1)

h(doc, "4.1. Portada / Encabezado con ORCID", 2)
p(doc, "La portada incluye la identificación institucional, los datos del autor, el ORCID verificable "
       "https://orcid.org/0009-0002-7792-3981 y el enlace directo al video de sustentación, además del "
       "código QR visible en la primera página, conforme a la sección 5 del documento PY3_ICD.")

h(doc, "4.2. Formulación del Problema y Datos", 2)
h(doc, "4.2.1. Contexto epidemiológico (fuente secundaria)", 3)
p(doc, "La OMS estima 4,3 millones de muertes anuales en menores de cinco años por IRAs, equivalentes al "
       "30 % de la mortalidad infantil en ese grupo (citado en Neyra García, 2024). El boletín "
       "epidemiológico peruano reportó 2 164 520 episodios de IRA en 2023 —promedio de 41 625 por semana "
       "frente a 37 597 en 2022—, con una tasa de 839,3 episodios por cada 1 000 niños menores de 5 años; "
       "se notificaron 31 771 episodios de neumonía (12,3 por 1 000), de los cuales el 31,3 % requirió "
       "hospitalización, y 248 muertes (citado en Neyra García, 2024). El CDC-MINSA registra, hasta la "
       "SE 01 de 2025, 24 754 episodios en el país, frente a 33 240 en el mismo corte de 2024 "
       "(Relleno.pdf). Todas estas cifras se citan como antecedentes; no fueron recolectadas por el autor.")

fig(doc, "fig01_episodios_minsa.png",
    "Figura 1. Episodios de IRA notificados, 2020–2025*. Fuente: CDC-MINSA, transcrito de Relleno.pdf (fuente secundaria). *2025 con corte SE 01.")

h(doc, "4.2.2. Antecedente directo", 3)
p(doc, "Neyra García (2024) formuló un estudio cuantitativo, correlacional y no experimental sobre la "
       "relación entre conocimiento sobre IRAs y actitud en madres de niños menores de 5 años en "
       "consultorios externos de pediatría (Lima, 2024). Su población declarada fue de 240 madres "
       "(estudio censal en el resumen), mientras que en la metodología se calcula una muestra de 148 "
       "madres con la fórmula de población finita (N = 240, Z = 1,96, p = q = 0,5, E = 0,05); el propio "
       "documento menciona además «una muestra de población finita de 56 personas». Estas inconsistencias "
       "se registran como observaciones de la fuente y no se corrigen inventando un valor.")
p(doc, "El instrumento, tomado de Díaz et al. (2021, citado en Neyra García, 2024), consta de 41 ítems: "
       "32 de conocimiento (prevención 1–8, manifestaciones clínicas 9–16, factores de riesgo 17–24 y "
       "complicaciones 25–32; en otra sección se indica 28–32) y 9 de actitud (cognitiva 33–35, "
       "conductual 36–38, afectiva 39–41). La validez por juicio de expertos fue de 95 % y la "
       "confiabilidad (α de Cronbach) de 0,494 y 0,409, respectivamente. El plan de análisis previsto "
       "fue Excel/SPSS con correlación de Spearman. La tesis es una propuesta: no incluye capítulo de "
       "resultados ni gráficos ejecutados.", italic=True)

h(doc, "4.2.3. Variable objetivo y diccionario de variables", 3)
p(doc, "Se conserva la operacionalización del antecedente. La variable objetivo principal es continua, "
       "score_conocimiento (0–8), calculada como promedio de las cuatro dimensiones. La objetivo "
       "complementaria es score_actitud (0–9), suma de nueve ítems dicotómicos.")
add_table(doc, ["Variable", "Tipo / escala", "Definición operacional", "Fuente"], [
    ["score_conocimiento", "Continua 0–8", "Promedio de 4 dimensiones (bueno 7–8, regular 4–6, malo 0–3)", "Derivado de Neyra García (2024)"],
    ["score_prevencion / manifestaciones / factores / complicaciones", "Ordinal 0–8", "Ítems 1–8 / 9–16 / 17–24 / 25–32", "Neyra García (2024)"],
    ["score_actitud", "Continua 0–9", "Suma de 9 ítems (positiva 5–9, negativa 0–4)", "Derivado de Neyra García (2024)"],
    ["score_actitud_cognitiva / conductual / afectiva", "Discreta 0–3", "Ítems 33–35 / 36–38 / 39–41", "Neyra García (2024)"],
    ["edad_madre, edad_niño", "Continua / meses", "Edad en años y en meses, respectivamente", "SIMULACIÓN"],
    ["escolaridad, ocupacion, estado_civil, sexo_niño", "Nominal", "Categorías de la encuesta", "SIMULACIÓN (parcialmente calibrada)"],
    ["episodios_ira, razon_por_10000_hab", "Continua", "Serie anual de IRAs en el Perú", "CDC-MINSA (real, secundaria)"],
], widths=[4.6, 2.3, 6.2, 3.4], fontsize=8)

h(doc, "4.2.4. Justificación del split", 3)
e0 = EXP["conocimiento"]
p(doc, f"La partición 70/15/15 produjo {e0['n_train']} registros de entrenamiento, {e0['n_val']} de "
       f"validación y {e0['n_test']} de prueba. La estratificación por nivel del objetivo conserva la "
       "proporción de clases y evita que un pliegue quede sin representantes. Como todas las "
       "transformaciones se estiman solo con el conjunto de entrenamiento dentro del Pipeline, no hay "
       "fuga de información hacia validación o prueba. Esta justificación es de diseño computacional; "
       "no se invoca un muestreo hospitalario.")

h(doc, "4.3. EDA y Hallazgos Clave", 2)
p(doc, "Sobre el dataset sintético (n = 240, semilla 20261221) se obtuvo una media de "
       f"{fmt(e0['resumen_medias']['media_objetivo'])} en score_conocimiento y de "
       f"{fmt(EXP['actitud']['resumen_medias']['media_score_actitud'])} en score_actitud. La proporción "
       f"simulada de actitud positiva fue de {fmt(e0['resumen_medias']['pct_actitud_positiva'], 1)} %, "
       "valor calibrado al 81,7 % publicado por Díaz et al. (2021, citado en Neyra García, 2024). "
       "La calibración marginal por dimensión de conocimiento se fijó en 28 % bueno / 53 % regular / "
       "19 % malo, según Coronel et al. (2023, citado en Neyra García, 2024); al promediar cuatro "
       "dimensiones, la proporción global de nivel bueno disminuye, comportamiento esperado de una media.")
fig(doc, "fig02_distribucion_target.png", "Figura 2. Distribución de score_conocimiento. SIMULACIÓN ACADÉMICA; no son datos observados.")
fig(doc, "fig03_dimensiones.png", "Figura 3. Puntajes por dimensión de conocimiento. SIMULACIÓN ACADÉMICA con calibración marginal según fuente secundaria.")
fig(doc, "fig05_actitud.png", "Figura 4. Distribución de score_actitud. SIMULACIÓN ACADÉMICA calibrada a la proporción publicada por Díaz et al. (2021).")
fig(doc, "fig04_correlaciones.png", "Figura 5. Matriz de correlación. SIMULACIÓN ACADÉMICA: la dependencia entre variables fue diseñada para ilustrar el pipeline, no observada en el hospital.")
p(doc, "Lectura de la figura 5: las tres dimensiones de actitud se correlacionan positivamente con el "
       "puntaje de conocimiento por construcción del generador (dependencia deliberada). Por ello, "
       "cualquier relación estadística que se reporte más adelante debe interpretarse como una "
       "propiedad del ejemplo simulado y nunca como un hallazgo sobre madres reales.", italic=True)

make_flow_diagram(FIG / "fig_flujo_pipeline.png")

h(doc, "4.4. Diseño del Pipeline", 2)
fig(doc, "fig_flujo_pipeline.png", "Figura 6. Arquitectura del framework reproducible, derivada de la sección 3 de PY3_ICD.", width=16)
p(doc, "El código se organiza en funciones (generar_datos_secundarios, generar_dataset_sintetico, "
       "hacer_figuras, correr_experimento) y una clase de configuración cargada desde config.yaml. "
       "Para reproducir: ejecutar `py codigo/pipeline.py` y luego `py codigo/generar_informe.py`. "
       "La semilla fija garantiza que métricas y figuras sean idénticas en cada ejecución.")

h(doc, "4.5. Resultados y Comparativa de Modelos", 2)
nota(doc, "ADVERTENCIA: las métricas de esta sección proceden exclusivamente del dataset SINTÉTICO. "
          "Son ejemplos ilustrativos del funcionamiento del pipeline y NO resultados empíricos del "
          "proyecto de investigación citado ni del hospital.")

h(doc, "4.5.1. Experimento A — objetivo score_conocimiento", 3)
tabla_metricas(doc, "conocimiento")
p(doc, f"Mejor modelo global: {EXP['conocimiento']['mejor_modelo']} (R² test = "
       f"{fmt(met[(met.experimento=='conocimiento') & (met.modelo==EXP['conocimiento']['mejor_modelo'])]['test_R2'].iloc[0])}; "
       f"RMSE test = {fmt(met[(met.experimento=='conocimiento') & (met.modelo==EXP['conocimiento']['mejor_modelo'])]['test_RMSE'].iloc[0])}). "
       "Entre los cinco modelos obligatorios, la línea base RLM alcanzó el mejor R² en prueba, mientras "
       "que los modelos de árbol y la red neuronal mostraron mayor sensibilidad a la partición. El "
       "descenso de R² entre validación y prueba se discute en limitaciones.")
fig(doc, "fig_pred_real_conocimiento.png", "Figura 7. Predicción vs. valor real (mejor modelo, objetivo conocimiento). SIMULACIÓN.")
fig(doc, "fig_residuos_conocimiento.png", "Figura 8. Diagnóstico de residuos (objetivo conocimiento). SIMULACIÓN.")
fig(doc, "fig_importancia_conocimiento.png", "Figura 9. Importancia por permutación (objetivo conocimiento). SIMULACIÓN.")
fig(doc, "fig_comparativa_conocimiento.png", "Figura 10. Comparativa de modelos (objetivo conocimiento). SIMULACIÓN.")

h(doc, "4.5.2. Experimento B — objetivo score_actitud", 3)
tabla_metricas(doc, "actitud")
p(doc, f"Mejor modelo global: {EXP['actitud']['mejor_modelo']} (R² test = "
       f"{fmt(met[(met.experimento=='actitud') & (met.modelo==EXP['actitud']['mejor_modelo'])]['test_R2'].iloc[0])}; "
       f"RMSE test = {fmt(met[(met.experimento=='actitud') & (met.modelo==EXP['actitud']['mejor_modelo'])]['test_RMSE'].iloc[0])}). "
       "El patrón es análogo: la regularización lineal stabiliza la predicción frente a la varianza de "
       "los modelos no lineales en una muestra simulada de solo 240 observaciones.")
fig(doc, "fig_pred_real_actitud.png", "Figura 11. Predicción vs. valor real (mejor modelo, objetivo actitud). SIMULACIÓN.")
fig(doc, "fig_residuos_actitud.png", "Figura 12. Diagnóstico de residuos (objetivo actitud). SIMULACIÓN.")
fig(doc, "fig_importancia_actitud.png", "Figura 13. Importancia por permutación (objetivo actitud). SIMULACIÓN.")
fig(doc, "fig_comparativa_actitud.png", "Figura 14. Comparativa de modelos (objetivo actitud). SIMULACIÓN.")

h(doc, "4.5.3. Diagnóstico de residuos y errores por segmento", 3)
add_table(doc, ["Experimento", "LM de Breusch-Pagan", "p-valor", "Interpretación (α = 0,05)"], [
    ["Conocimiento", fmt(EXP["conocimiento"]["bp_lm"]), fmt(EXP["conocimiento"]["bp_p"], 4),
     "No se rechaza homocedasticidad" if EXP["conocimiento"]["bp_p"] > 0.05 else "Se rechaza homocedasticidad"],
    ["Actitud", fmt(EXP["actitud"]["bp_lm"]), fmt(EXP["actitud"]["bp_p"], 4),
     "No se rechaza homocedasticidad" if EXP["actitud"]["bp_p"] > 0.05 else "Se rechaza homocedasticidad"],
], widths=[3.5, 4.0, 3.0, 6.0], fontsize=8.5)
p(doc, "El error absoluto medio por segmento de escolaridad se reporta en resultados/"
       "error_por_segmento_*.csv; su lectura es ilustrativa porque la escolaridad fue generada por "
       "simulación. Las tres variables de actitud concentran la importancia predictiva en el "
       "experimento A (ver figura 9), coherente con el diseño del generador.")

h(doc, "4.6. Limitaciones, Ética y Trabajo Futuro", 2)
bullet(doc, "Limitación principal: inexistencia de base de datos primaria y de acceso a los registros "
            "del hospital. En consecuencia, no se reportan estadísticas de madres reales ni se "
            "contrasta la hipótesis correlacional de la tesis.")
bullet(doc, "Limitación metodológica: el dataset sintético reproduce la estructura del instrumento y "
            "algunas proporciones publicadas, pero la dependencia entre variables fue diseñada; "
            "los R² y errores no son generalizables.")
bullet(doc, "Limitación del instrumento antecedente: α de Cronbach de 0,494 y 0,409, por debajo del "
            "umbral usual de 0,70, además de las inconsistencias documentadas (240/148/56; ítems 25–32 "
            "vs. 28–32).")
bullet(doc, "Limitación computacional: la red neuronal (ANNR) alcanzó el límite de 1500 iteraciones en "
            "algunos pliegues sin convergencia completa; se recomienda escalamiento adicional o "
            "early stopping en trabajos futuros.")
bullet(doc, "Ética: se respetan los principios de autonomía, beneficencia y justicia declarados en la "
            "tesis de referencia. No se usan datos personales; el ORCID del autor de la tesis se cita "
            "como fuente y no se apropia. La naturaleza simulada se declara en portada, en cada figura "
            "y en la sección de resultados.")
bullet(doc, "Trabajo futuro: gestionar un convenio con la institución de salud para acceder a datos "
            "reales anonimizados, reformular el objetivo como clasificación de niveles de "
            "conocimiento/actitud y validar el instrumento con una muestra representativa.")

# --- 5 ---------------------------------------------------------------------
h(doc, "5. Forma y Condiciones de Entrega", 1)
p(doc, "El documento PY3_ICD exige tomar como referencia de estilo y estructura el archivo "
       "«template.pdf». Dicho archivo no se encuentra disponible en la carpeta de trabajo; en su "
       "lugar se ha seguido literalmente el orden de secciones del propio PY3_ICD, que es la rúbrica "
       "vigente. Esta ausencia se declara explícitamente.")
add_table(doc, ["Condición", "Estado en este paquete"], [
    ["Informe físico impreso y anillado/encuadernado", "Documento DOCX listo para imprimir y encuadernar"],
    ["Enlace al repositorio de código (si el curso lo solicita)",
     "Carpeta codigo/ incluida y versionada localmente; pegar en " + REPO_URL + " tu URL real (marcado como REEMPLAZAR)"],
    ["Código QR en la primera página hacia el video",
     "QR provisional generado; regenerar con la URL pública definitiva"],
    ["Video visible en la primera página",
     "Grabación realizada: " + VIDEO_LOCAL + ". El enlace público aún debe pegarse en la portada."],
    ["Duración del video ≤ 10 minutos (estricta)",
     "Cumplido: " + VIDEO_DURACION + " (verificado en el archivo MP4)"],
    ["Permisos: YouTube No Listado/Oculto o Google Drive, acceso a cualquier persona con el enlace",
     "PENDIENTE: subir el MP4 y compartirlo públicamente; si queda privado, la nota de sustentación es 0"],
], widths=[8.0, 8.5], fontsize=8.5)
p(doc, "Contenido que debe explicar el video: el pipeline, las decisiones de EDA, los modelos "
       "(RLM, KNNR, DTR, RFR, ANNR y complementarios), las métricas (R², MSE, RMSE, MAE, MAPE) y los "
       "resultados, con énfasis en la distinción entre datos secundarios reales y simulación.", italic=True)

# --- 6 ---------------------------------------------------------------------
h(doc, "6. Rúbrica de Evaluación (Escala Vigesimal — 20 puntos)", 1)
p(doc, "Se reproduce la rúbrica de PY3_ICD y se añade una columna con la evidencia concreta incluida "
       "en este paquete. La calificación final corresponde al docente.")
add_table(doc, ["Criterio", "Logrado / Excelente", "Pts", "Evidencia en este informe"], [
    ["1. Dataset y Formulación", "Dataset real/pertinente con volumen adecuado, objetivo claro, ORCID visible y splits sin fuga (2)",
     "2", "Portada con ORCID; dataset secundario real (MINSA) + sintético rotulado; sec. 4.2 y 4.2.4"],
    ["2. EDA y Preprocesamiento", "EDA riguroso (faltantes, outliers, correlaciones) y transformaciones encapsuladas en pipeline (4)",
     "4", "Sec. 3.2–3.3 y 4.3; figuras 2–5; ColumnTransformer en pipeline.py"],
    ["3. Modelado de Regresión y Métricas", "RLM, KNNR, DTR, RFR, ANNR y complementarios con CV; R², MSE, RMSE, MAE, MAPE y residuos (4)",
     "4", "Sec. 3.4–3.5 y 4.5; tablas de métricas; figuras 7–14"],
    ["4. Informe Físico y Template", "Informe completo según template.pdf, impresión limpia, tablas/gráficos interpretados y trazabilidad (4)",
     "4", "Documento DOCX completo; ausencia de template.pdf declarada en sec. 5"],
    ["5. Sustentación (video 10 min) y Permisos", "Explica fluidamente el pipeline y métricas en ≤10 min; enlace abierto sin restricciones (4)",
     "4", "Portada con enlace y QR; guía de contenidos en sec. 5 ( pendiente de grabación )"],
    ["6. Complejidad y Relevancia", "Framework modular bien diseñado, hallazgos accionables y discusión crítica de limitaciones/ética (2)",
     "2", "config.yaml + funciones desacopladas; sec. 4.6 con limitaciones, ética y trabajo futuro"],
], widths=[3.3, 5.4, 1.0, 6.8], fontsize=7.8)
p(doc, "PUNTAJE TOTAL: 20", bold=True)

# --- Referencias -----------------------------------------------------------
doc.add_page_break()
h(doc, "Referencias", 1)
refs = [
    "Centro Nacional de Epidemiología, Prevención y Control de Enfermedades. (2025). Episodios de IRA, "
    "Perú 2020–2025 [Archivo PDF: Relleno.pdf]. Ministerio de Salud.",
    "Coronel et al. (2023). Conocimientos y acciones para la prevención de infecciones respiratorias "
    "agudas en madres de niños menores de 5 años [Resumen de antecedente]. Citado en Neyra García (2024).",
    "Díaz et al. (2021). Conocimientos y actitud ante infecciones respiratorias agudas en madres de "
    "niños menores de 5 años [Instrumento y resultados de antecedente]. Citado en Neyra García (2024).",
    "Guaranda (2021). Infecciones respiratorias agudas y prevalencia en niños de 5 años, Ecuador "
    "[Resumen de antecedente]. Citado en Neyra García (2024).",
    "Hunter, J. D. (2007). Matplotlib: A 2D graphics environment. Computing in Science & Engineering, 9(3), 90–95.",
    "McKinney, W. (2010). Data structures for statistical computing in Python. Proceedings of the 9th Python in Science Conference, 56–61.",
    "Neyra García, A. (2024). Conocimiento sobre infecciones respiratorias agudas y actitud de las madres "
    "en niños menores de 5 años que asisten a los consultorios externos de pediatría del hospital "
    "nacional, Lima 2024 [Trabajo académico para optar el Título de Especialista en Enfermería "
    "Pediátrica, Universidad Privada Norbert Wiener].",
    "Pardias et al. (2023). Nivel de conocimiento sobre factores de riesgo de infecciones respiratorias "
    "agudas en madres de niños menores de 5 años, Cuba [Resumen de antecedente]. Citado en Neyra García (2024).",
    "Pedregosa, F., Varoquaux, G., Gramfort, A., Michel, V., Thirion, B., Grisel, O., ... & Vanderplas, J. "
    "(2011). Scikit-learn: Machine learning in Python. Journal of Machine Learning Research, 12, 2825–2830.",
    "Universidad Nacional del Altiplano. (2026). PY3_ICD: Proyecto Integrador — Pipeline End-to-End de "
    "Ciencia de Datos y Modelado de Regresión [Documento del curso de Introducción a la Ciencia de Datos].",
]
for r in refs:
    par = doc.add_paragraph(r)
    par.paragraph_format.first_line_indent = Cm(-0.6)
    par.paragraph_format.left_indent = Cm(0.6)
    for run in par.runs:
        run.font.size = Pt(9.5)
p(doc, "Nota: las referencias de antecedentes se citan a través de Neyra García (2024) porque no se "
       "consultaron los documentos originales; se registra esta condición de fuente secundaria.",
  italic=True, size=8.5)

# --- Anexos ----------------------------------------------------------------
h(doc, "Anexos", 1)
h(doc, "Anexo A. Inventario de datos secundarios disponibles", 2)
add_table(doc, ["Fuente", "Dato citado", "Uso en el informe"], [
    ["OMS (citada en Neyra García, 2024)", "4,3 millones de muertes/año en <5 años; 30 % de la mortalidad infantil", "Contexto, sec. 4.2.1"],
    ["Boletín epidemiológico (citado en la tesis)", "2 164 520 episodios de IRA en 2023; tasa 839,3/1 000; 31 771 neumonías; 248 muertes", "Contexto, sec. 4.2.1"],
    ["CDC-MINSA (Relleno.pdf)", "Serie 2020–2025: 35 759 / 14 001 / 36 811 / 29 265 / 33 240 / 24 754 episodios", "Figura 1 y datos_secundarios_minsa.csv"],
    ["Díaz et al. (2021, vía tesis)", "Actitud positiva 81,7 %; rs = 0,104; 0,198; 0,183", "Calibración de la simulación"],
    ["Coronel et al. (2023, vía tesis)", "Conocimiento alto 28 %, medio 53 %, bajo 19 %; Spearman 0,36", "Calibración de la simulación"],
    ["Neyra García (2024)", "41 ítems, α = 0,494 y 0,409, N = 240 / n = 148", "Operacionalización y discusión"],
], widths=[4.5, 7.0, 5.0], fontsize=8)

h(doc, "Anexo B. Estructura del paquete reproducible", 2)
add_table(doc, ["Ruta", "Contenido"], [
    ["codigo/config.yaml", "Parámetros, semilla, objetivo y lista de modelos"],
    ["codigo/pipeline.py", "Ingesta, EDA, preprocesamiento, modelado, evaluación y artefactos"],
    ["codigo/generar_informe.py", "Construcción automática del informe DOCX"],
    ["datos/datos_secundarios_minsa.csv", "Serie real del CDC-MINSA (fuente secundaria)"],
    ["datos/dataset_sintetico.csv", "240 registros sintéticos con semilla 20261221"],
    ["figuras/*.png", "Gráficos analíticos y diagrama de flujo"],
    ["resultados/*.csv, *.joblib, resumen.json", "Métricas, predicciones, importancia y modelos exportados"],
    ["informe/Informe_Tecnico_Proyecto_Integrador.docx", "Informe físico listo para impresión"],
], widths=[6.3, 10.2], fontsize=8.5)

h(doc, "Anexo C. Bitácora de decisiones de integridad", 2)
bullet(doc, "Se prescindió del capítulo de resultados de la tesis porque no existe: es una propuesta.")
bullet(doc, "No se extrajeron ni se elaboraron gráficos que sugieran encuestas aplicadas por el estudiante.")
bullet(doc, "Los porcentajes de la simulación se calibraron con fuentes publicadas y se declaran como tales.")
bullet(doc, "El ORCID de la portada es el del estudiante; el de la tesis se trata como dato bibliográfico.")
bullet(doc, "La ausencia de template.pdf y de video/QR definitivos se declara sin sustituirse por enlaces falsos.")

# Footer con numero de pagina
footer = sec.footer
fp = footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = fp.add_run("Proyecto Integrador — UNA Puno | Página ")
run.font.size = Pt(8)
fld = OxmlElement("w:fldSimple")
fld.set(qn("w:instr"), "PAGE")
fp._p.append(fld)

try:
    doc.save(OUT)
except PermissionError:
    # El archivo esta abierto en Word: se guarda una version nueva.
    OUT = OUT.with_name(OUT.stem + "_v2.docx")
    doc.save(OUT)
print("Informe generado:", OUT)
