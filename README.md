# Proyecto Integrador ICD — Predicción de IRA/Neumonías en Menores de 5 Años (MINSA, 2000–2025)

Pipeline end-to-end de Ciencia de Datos y modelado de regresión aplicado a datos **reales y abiertos** de vigilancia epidemiológica de Infecciones Respiratorias Agudas (IRA) del **MINSA/CDC del Perú**, para predecir semanalmente por departamento:

- **Objetivo principal (`neumonias_men5`):** casos semanales de neumonía en menores de 5 años.
- **Objetivo complementario (`hospitalizados_men5`):** hospitalizaciones semanales por neumonía en menores de 5 años.

Universidad Nacional del Altiplano — Escuela Profesional de Ingeniería Artificial y Ciencia de Datos.  
Curso: Introducción a la Ciencia de Datos / Proyecto Integrador.

## Autor y enlaces

- **Estudiante:** Raúl Bernabé Yana Machaca — Código de matrícula **266146**
- **ORCID:** [0009-0002-7792-3981](https://orcid.org/0009-0002-7792-3981)
- **Correo:** raulyana@est.unap.edu.pe
- **Repositorio GitHub:** [https://github.com/RaulYana124/Proyecto-de-Ciencia-de-Datos](https://github.com/RaulYana124/Proyecto-de-Ciencia-de-Datos)
- **Video de sustentación (Google Drive, duración 00:04:41, ≤ 10 min):** [https://drive.google.com/file/d/1feZQc0ehfpvEBv8VEQe8PPWn0PM8P0Z1/view?usp=sharing](https://drive.google.com/file/d/1feZQc0ehfpvEBv8VEQe8PPWn0PM8P0Z1/view?usp=sharing)
- **Informe final:** `informe/Informe_Tecnico_Proyecto_Integrador_ENTREGA_FINAL.pdf` y `.docx` (A4, portada con ORCID, enlace directo al video y código QR funcional).

## Fuente de datos y trazabilidad

- **Fuente oficial:** [Vigilancia epidemiológica de Infecciones Respiratorias Agudas (IRA)](https://www.datosabiertos.gob.pe/dataset/vigilancia-epidemiologica-de-infecciones-respiratorias-agudas-ira) — Plataforma Nacional de Datos Abiertos del Perú (`datosabiertos.gob.pe`), MINSA/CDC.
- **URL directa del CSV oficial:** <https://www.datosabiertos.gob.pe/sites/default/files/datos_abiertos_vigilancia_iras_2000_2025.csv>
- **Tamaño del CSV crudo:** 141,633,838 bytes (141.6 MB), 2,340,865 filas, 14 columnas, separador `;`, codificación UTF-8 con BOM.
- **SHA-256 verificado del CSV crudo oficial:** `8745ca115585fb23eaf8157eb2dc41474b25b8d4c9ac7ebf02a98a3b3cb5bb34`

> **¿Por qué el CSV crudo no está en el repositorio?** GitHub no admite archivos individuales mayores a 100 MB. Por eso el CSV crudo (141.6 MB) se descarga directamente del portal oficial con `codigo/preparar_datos.py --descargar` (el script verifica automáticamente su hash SHA-256). Los archivos derivados **sí están incluidos en el repositorio**:
> - `datos/dataset_ira_minsa_real.csv`: serie semanal agregada por departamento (**33,937 filas × 15 columnas**).
> - `datos/dataset_ira_minsa_modelado.csv`: muestra estratificada por departamento (**6,000 filas × 15 columnas**, semilla `20261221`) que consume directamente `pipeline.py`.
> - `datos/datos_secundarios_minsa.csv`: pequeña tabla de referencia secundaria MINSA usada en la fase inicial de contextualización.
> - `datos/trazabilidad_datos.json`: hashes SHA-256 de los CSV generados y conteos de filas/nulos.

Ambas rutas de `preparar_datos.py` (desde el crudo oficial o desde el agregado incluido) generan **archivos byte-idénticos** (verificado con SHA-256).

## Arquitectura y flujo reproducible

El framework es modular y se configura en `codigo/config.yaml`:

1. **Ingesta y preparación** (`codigo/preparar_datos.py`): lectura por *chunks* del CSV oficial, normalización territorial a 25 departamentos, filtrado de semanas 1–53 y años 2000–2025, agregación por `(ano, semana, departamento)`, ingeniería de variables (`mes_aprox`, `trimestre`, `es_invierno_andino`) y muestreo estratificado reproducible por departamento.
2. **Validación y EDA** (`codigo/pipeline.py`): control de tipos, nulos (0), duplicados por clave (0) y rango de semanas; estadísticos descriptivos, series anuales, estacionalidad, distribución por departamento, correlaciones y multicolinealidad, y generación del diagrama de flujo (`figuras/fig_flujo_pipeline.png`).
3. **Partición sin fuga de información:** 70 % entrenamiento (`4,199`), 15 % validación (`900`) y 15 % prueba (`901`), estratificada por cuartiles del objetivo. El `ColumnTransformer` (`StandardScaler` numérico + `OneHotEncoder` para `departamento`) se ajusta dentro de cada fold de `GridSearchCV` sobre *train*.
4. **Modelado y selección:** 7 modelos (RLM, KNNR, DTR, RFR, ANNR, Ridge y GradientBoosting) con `GridSearchCV` (`cv=5`, `scoring="neg_mean_squared_error"`). El mejor modelo se elige **únicamente por R² en validación** (el conjunto de prueba no interviene en la selección) y se evalúa una vez en prueba.
5. **Diagnóstico y artefactos:** R², MSE, RMSE, MAE y MAPE en validación y prueba; residuos vs. predicho, Q-Q, Breusch-Pagan y prueba de normalidad D'Agostino-Pearson; importancia por permutación sobre variables originales de entrada; error por departamento; exportación `.joblib`, CSV y JSON; e informe DOCX automático con QR (`codigo/generar_informe.py`).

## Resultados principales

### Experimento A — Target: `neumonias_men5`

Métricas en **prueba (hold-out)** de los 7 modelos (en **negrita** el seleccionado por R² de validación):

| Modelo | R² | MSE | RMSE | MAE | MAPE (%)* |
|---|---:|---:|---:|---:|---:|
| **GradientBoosting** | 0.913 | 146.83 | 12.12 | 7.48 | 56.78 |
| RFR | 0.902 | 164.86 | 12.84 | 7.90 | 58.76 |
| ANNR | 0.901 | 167.23 | 12.93 | 7.91 | 55.32 |
| KNNR | 0.844 | 262.46 | 16.20 | 9.39 | 69.52 |
| DTR | 0.838 | 272.58 | 16.51 | 9.92 | 74.67 |
| RLM | 0.793 | 348.11 | 18.66 | 12.09 | 125.97 |
| Ridge | 0.793 | 348.28 | 18.66 | 12.04 | 124.74 |

Métricas en **validación**:

| Modelo | R² | MSE | RMSE | MAE | MAPE (%)* |
|---|---:|---:|---:|---:|---:|
| **GradientBoosting** | 0.864 | 201.54 | 14.20 | 7.93 | 53.89 |
| RFR | 0.849 | 223.64 | 14.95 | 8.40 | 58.62 |
| ANNR | 0.849 | 224.56 | 14.99 | 8.53 | 51.94 |
| KNNR | 0.794 | 306.31 | 17.50 | 9.74 | 64.68 |
| DTR | 0.771 | 340.15 | 18.44 | 10.69 | 73.51 |
| Ridge | 0.733 | 397.33 | 19.93 | 12.70 | 125.30 |
| RLM | 0.732 | 398.78 | 19.97 | 12.74 | 125.92 |

### Experimento B — Target: `hospitalizados_men5`

Métricas en **prueba (hold-out)** (en **negrita** el seleccionado por R² de validación). Nota: este experimento usa `neumonias_men5` como predictor, por lo que estima hospitalización a partir de casos de neumonía concurrentes:

| Modelo | R² | MSE | RMSE | MAE | MAPE (%)* |
|---|---:|---:|---:|---:|---:|
| **GradientBoosting** | 0.906 | 17.87 | 4.23 | 2.61 | 49.25 |
| ANNR | 0.903 | 18.39 | 4.29 | 2.72 | 53.30 |
| RFR | 0.903 | 18.41 | 4.29 | 2.67 | 51.03 |
| Ridge | 0.883 | 22.29 | 4.72 | 3.04 | 62.21 |
| RLM | 0.882 | 22.41 | 4.73 | 3.06 | 62.86 |
| DTR | 0.861 | 26.47 | 5.14 | 3.14 | 57.79 |
| KNNR | 0.856 | 27.24 | 5.22 | 3.35 | 63.22 |

Métricas en **validación**:

| Modelo | R² | MSE | RMSE | MAE | MAPE (%)* |
|---|---:|---:|---:|---:|---:|
| **GradientBoosting** | 0.910 | 19.77 | 4.45 | 2.55 | 46.75 |
| RFR | 0.904 | 21.07 | 4.59 | 2.59 | 47.63 |
| ANNR | 0.901 | 21.73 | 4.66 | 2.69 | 50.29 |
| Ridge | 0.891 | 23.83 | 4.88 | 2.88 | 57.27 |
| RLM | 0.891 | 23.84 | 4.88 | 2.89 | 57.69 |
| DTR | 0.878 | 26.62 | 5.16 | 2.87 | 53.78 |
| KNNR | 0.876 | 27.08 | 5.20 | 3.14 | 59.86 |

\* **Nota metodológica sobre MAPE:** el objetivo admite ceros exactos (4.32 % en `neumonias_men5` y 16.80 % en `hospitalizados_men5`). Para evitar divisiones por cero artificiales, MAPE se calcula promediando `|y − ŷ| / y` **únicamente sobre observaciones con `y > 0`**. En departamentos con pocos casos (mediana = 15 casos/semana), errores absolutos pequeños producen porcentajes altos; por ello MAPE debe interpretarse junto con RMSE y MAE.

**Hallazgos clave:**
- `GradientBoosting` gana en validación y en prueba en ambos experimentos (`neumonias_men5`: R² test = **0.913**, RMSE = **12.12**, MAE = **7.48**).
- Las variables más importantes por permutación para neumonías `<5` son `ira_no_neumonia`, `ano` y `departamento` (carga epidemiológica contemporánea, tendencia interanual y heterogeneidad territorial).
- Los residuos presentan heterocedasticidad (Breusch-Pagan p < 0.001) y colas pesadas no normales (picos epidémicos y caída 2020–2021 por COVID-19), por lo que se discuten limitaciones y trabajo futuro (modelos de conteo, intervalos de predicción y pronóstico rezagado t+1).

## Cómo reproducir el proyecto

Requisitos: Python 3.12+ (desarrollado y verificado en Python 3.14 en Windows, CPU). Versiones exactas en `requirements.txt`.

Desde la raíz del repositorio (PowerShell o terminal estándar):

```powershell
# 1. Instalar dependencias
py -m pip install -r requirements.txt

# 2. (Opcional: los CSV derivados YA están incluidos en datos/)
# Regenerar muestra desde el agregado incluido (sin descargar nada):
py codigo/preparar_datos.py

# Para descargar el CSV crudo oficial de 141.6 MB y reconstruir todo desde la fuente:
# py codigo/preparar_datos.py --descargar

# 3. Ejecutar pipeline completo (≈2–3 min en CPU: EDA, 70 GridSearchCV, métricas, figuras, modelos)
py codigo/pipeline.py

# 4. Generar el informe DOCX (lee video/enlace.txt para la portada y el QR)
py codigo/generar_informe.py
```

Para convertir el DOCX a PDF en Windows basta abrirlo en Microsoft Word (*Archivo → Exportar → PDF*) o ejecutar `ExportAsFixedFormat` por COM.

## Estructura del repositorio

```text
.
├── README.md
├── requirements.txt
├── codigo/
│   ├── config.yaml                 # Semilla, rutas, URL/SHA-256, features, modelos e hiperparámetros
│   ├── preparar_datos.py           # Descarga (opcional), agregación, muestreo y SHA-256
│   ├── pipeline.py                 # Validación, EDA, modelado CV, evaluación y diagnóstico
│   └── generar_informe.py          # Generación del informe técnico DOCX con QR
├── datos/
│   ├── dataset_ira_minsa_real.csv        # Agregado semanal por departamento (33,937 filas)
│   ├── dataset_ira_minsa_modelado.csv    # Muestra estratificada (6,000 filas)
│   ├── datos_secundarios_minsa.csv       # Tabla secundaria de referencia inicial
│   └── trazabilidad_datos.json           # Hashes SHA-256 y conteos
├── resultados/
│   ├── metricas_consolidadas.csv         # Val y test (R², MSE, RMSE, MAE, MAPE) de los 7 modelos
│   ├── modelo_final_*.joblib             # Mejor pipeline entrenado por experimento
│   ├── predicciones_*.csv                # Predicciones vs. valores reales en prueba
│   ├── importancia_*.csv                 # Importancia por permutación
│   ├── error_por_segmento_*.csv          # MAE por departamento en prueba
│   ├── serie_anual_resumen.csv
│   └── resumen.json                      # Configuración, mejores hiperparámetros y pruebas estadísticas
├── figuras/                        # Gráficos EDA, diagrama de flujo, evaluación y QR
├── informe/
│   ├── Informe_Tecnico_Proyecto_Integrador_ENTREGA_FINAL.docx
│   └── Informe_Tecnico_Proyecto_Integrador_ENTREGA_FINAL.pdf
└── video/
    ├── enlace.txt                    # URL pública de Google Drive del video
    ├── Grabacion.mp4                 # Video de sustentación (00:04:41)
    ├── Diapositivas_Sustentacion.pptx / _v2.pptx
    └── guion_video.md                # Materiales de la sesión de grabación
```

## Ética y privacidad

Se utilizan exclusivamente datos agregados y públicos publicados por el MINSA/CDC en la Plataforma Nacional de Datos Abiertos del Perú, sin información personal ni identificable de pacientes. No se emplean registros clínicos privados. El modelado tiene fines académicos de estimación contemporánea (*nowcasting* semanal) y no reemplaza la evaluación clínica ni los sistemas oficiales de alerta epidemiológica.
