# Proyecto Integrador — Pipeline End-to-End de Ciencia de Datos y Modelado de Regresión

Paquete completo generado siguiendo **literalmente** la estructura y la rúbrica de `PY3_ICD.pdf`
(Universidad Nacional del Altiplano, Escuela Profesional de Ingeniería Artificial y Ciencia de Datos).

## ⚠️ Integridad académica (leer primero)

- **No se usaron registros primarios del hospital** (no se poseen).
- `datos_secundarios_minsa.csv`: datos **reales** transcritos de `Relleno.pdf` (CDC-MINSA). Se citan como **fuente secundaria**.
- `dataset_sintetico.csv`: **SIMULACIÓN ACADÉMICA** con semilla `20261221`, calibrada con proporciones publicadas en los antecedentes (Díaz 2021, Coronel 2023, Guaranda 2021, Pardias 2023, todos vía Neyra García 2024).
- Las métricas del informe son **ejemplos ilustrativos** del pipeline, **no resultados empíricos**.
- `T061_02884358_S.pdf` es una **propuesta** (sin capítulo de resultados y sin gráficos ejecutados); por eso no se extrajeron cifras propias de ella.
- **No existe `template.pdf`** en la carpeta; se declaró en la sección 5 del informe y se siguió el orden del propio `PY3_ICD`.

## Archivos

| Ruta | Contenido |
|---|---|
| `informe/Informe_Tecnico_Proyecto_Integrador.docx` | Informe físico completo (portada, secciones 1–6, referencias APA 7 y anexos). Listo para imprimir y encuadernar. |
| `codigo/config.yaml` | Semilla, n, targets, features, split, CV y lista de modelos. |
| `codigo/pipeline.py` | Ingesta → EDA → preprocesamiento → modelado → evaluación → artefactos. |
| `codigo/generar_informe.py` | Regenera el DOCX a partir de los resultados. |
| `datos/datos_secundarios_minsa.csv` | Serie real CDC-MINSA 2020–2025. |
| `datos/dataset_sintetico.csv` | 240 registros simulados. |
| `figuras/*.png` | Gráficos EDA, predicción vs real, residuos, importancia, comparativa, flujo y placeholder de QR. |
| `resultados/metricas_consolidadas.csv` | R², MSE, RMSE, MAE y MAPE en validación y prueba para los 7 modelos × 2 objetivos. |
| `resultados/resumen.json` | Mejores modelos, hiperparámetros, tamaños de split y pruebas de residuos. |
| `resultados/*.joblib` | Modelos finales exportados. |

## Reproducción

```powershell
py 'codigo\pipeline.py'
py 'codigo\generar_informe.py'
```

La semilla fija garantiza que las mismas ejecuciones reproduzcan idénticamente tablas y figuras.

## Repositorio de código

Ya existe un repositorio Git **local** en esta carpeta con un primer commit (`1d48b36`). La URL que aparece en la portada del informe (`https://github.com/TU-USUARIO/proyecto-integrador-icd`) es un **marcador de posición**, no un enlace real. Para obtener tu URL definitiva:

```powershell
# 1) Crear el repo vacío en github.com (sin README ni licencia)
# 2) Desde esta carpeta:
git remote add origin https://github.com/TU-USUARIO/TU-REPO.git
git push -u origin main
# 3) Copiar esa URL y reemplazarla en la portada del DOCX y en la sección 5
```

No se copió el repositorio de ningún otro estudiante: hacerlo sería atribuirse código ajeno.

## Pendiente **solo** del estudiante (no se inventó)

1. Datos de la portada ya completados: **Raúl Bernabé Yana Machaca**, código **266146**, correo `raulyana@est.unap.edu.pe` y ORCID `https://orcid.org/0009-0002-7792-3981`.
2. Grabar el **video de sustentación ≤ 10 min** y pegar el enlace público (YouTube No Listado/Oculto o Google Drive) con permiso de *«cualquier persona con el enlace»*. Si queda privado, la nota de sustentación es **0**.
3. Reemplazar el **QR placeholder** de la primera página por el QR del enlace definitivo.
4. Pegar la **URL del repositorio de código** si el curso la solicita.
5. Imprimir y **encuadernar/anillar** el informe.

## Resultados ilustrativos obtenidos

| Objetivo | Mejor modelo | R² test | RMSE test | MAE test | MAPE test |
|---|---|---:|---:|---:|---:|
| `score_conocimiento` | Ridge | 0.301 | 1.337 | 1.101 | 27.13 % |
| `score_actitud` | Ridge | 0.429 | 1.283 | 0.979 | 20.29 % |

Mejor modelo entre los cinco obligatorios: **RLM** en conocimiento (R² test 0.291) y **RLM** en actitud (R² test 0.364). Estos valores corresponden a la simulación y se reportan únicamente como demostración del pipeline.
