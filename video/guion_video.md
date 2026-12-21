# Guion para el video de sustentación (≤ 10 min)

Lee el texto de cada diapositiva. El guion completo también está en las notas del orador del PPTX.
Tiempo total estimado: **9 min 25 s**.

> No improvisar cifras: todo número mencionado es fuente secundaria o simulación rotulada.

## Diapositiva 1 — 1. Presentación  (~65 s)

Buenos días. Soy Raúl Bernabé Yana Machaca, estudiante de Ingeniería de Inteligencia Artificial y Ciencia de Datos de la Universidad Nacional del Altiplano. Presento el proyecto integrador: un pipeline de extremo a extremo de ciencia de datos y modelado de regresión, aplicado al análisis del conocimiento y la actitud materna frente a infecciones respiratorias agudas en menores de cinco años. Mi código de matrícula es 266146 y mi ORCID es cero, cero, cero nueve, guion, cero, cero, cero dos, guion, siete, siete, nueve, dos, guion, tres, nueve, ocho, uno.

## Diapositiva 2 — 2. El problema y el antecedente  (~65 s)

Las infecciones respiratorias agudas son la principal causa de mortalidad infantil. La Organización Mundial de la Salud estima 4,3 millones de muertes al año en menores de cinco años, lo que representa el 30 por ciento de las muertes infantiles en ese grupo. Como antecedente tomo el trabajo de Neyra García, del año 2024, una investigación correlacional sobre el conocimiento y la actitud de madres en consultorios externos de pediatría de Lima. Debo aclarar que ese documento es una propuesta: no contiene resultados ejecutados ni gráficos de campo. Por eso yo no presento datos recolectados en ningún hospital.

## Diapositiva 3 — 3. Objetivo y decisión metodológica  (~70 s)

El objetivo fue formular, implementar y sustentar un pipeline modular de ciencia de datos con predicción continua. Como no cuento con base de datos primaria, adapté el trabajo en dos partes. Primero, utilicé datos reales y verificables del Ministerio de Salud sobre episodios de infecciones respiratorias agudas entre 2020 y 2025. Segundo, generé un conjunto de datos sintético con semilla fija, calibrado con proporciones publicadas en los antecedentes. Cada cifra del informe aparece rotulada como fuente secundaria o como simulación académica.

## Diapositiva 4 — 4. Arquitectura del pipeline  (~80 s)

El framework tiene cinco etapas. Uno: ingesta y validación, con esquema de columnas, tipos de datos y partición estricta en entrenamiento, validación y prueba, para evitar fuga de información. Dos: análisis exploratorio, con estadísticos descriptivos, distribución, valores faltantes, atípicos y correlaciones. Tres: preprocesamiento dentro de un ColumnTransformer, con escalamiento y codificación de categóricas. Cuatro: entrenamiento con siete modelos de regresión y validación cruzada de cinco pliegues. Cinco: evaluación con R cuadrado, MSE, RMSE, MAE y MAPE, análisis de residuos e importancia de variables.

## Diapositiva 5 — 5. Variables y análisis exploratorio  (~70 s)

El instrumento de referencia tiene 41 ítems: 32 de conocimiento, organizados en prevención, manifestaciones clínicas, factores de riesgo y complicaciones; y 9 de actitud, en las dimensiones cognitiva, conductual y afectiva. La variable objetivo principal es el puntaje de conocimiento, en escala de 0 a 8, y la complementaria es el puntaje de actitud, de 0 a 9. En el análisis exploratorio mostré la serie real del Ministerio de Salud y las distribuciones simuladas, siempre con la etiqueta de simulación académica visible en cada figura.

## Diapositiva 6 — 6. Modelos y métricas  (~70 s)

Comparé los cinco modelos obligatorios: regresión lineal múltiple, K vecinos más cercanos, árbol de decisión, bosque aleatorio y red neuronal MLP. Añadí Ridge y Gradient Boosting como modelos complementarios para contrastar sesgo y varianza. Todos se ajustaron con validación cruzada y búsqueda de hiperparámetros. Las métricas obligatorias se reportaron en validación y en prueba: R cuadrado, error cuadrático medio, raíz del error cuadrático medio, error absoluto medio y error absoluto porcentual medio.

## Diapositiva 7 — 7. Resultados ilustrativos  (~75 s)

Los resultados que voy a mostrar son ejemplos ilustrativos del funcionamiento del pipeline, no hallazgos empíricos. Para el puntaje de conocimiento, el mejor modelo fue Ridge, con R cuadrado de 0,301 y RMSE de 1,337 en prueba. Para el puntaje de actitud, Ridge alcanzó R cuadrado de 0,429 y RMSE de 1,283. Entre los cinco modelos obligatorios, la regresión lineal múltiple obtuvo los mejores resultados. También verifiqué homocedasticidad con la prueba de Breusch-Pagan y analicé el error por segmentos según nivel de escolaridad.

## Diapositiva 8 — 8. Limitaciones, ética y cierre  (~70 s)

La limitación principal es la ausencia de datos primarios. En ningún momento presenté la simulación como evidencia real. La ética del trabajo se resume en tres principios: autonomía, beneficencia y justicia; además, el ORCID de la tesis se cita como fuente y no se adopta como propio. Como trabajo futuro recomiendo gestionar un convenio con la institución de salud para obtener datos anonimizados reales. El informe físico, el código y los gráficos están disponibles en la carpeta del proyecto. Muchas gracias.

---

**Tiempo total: 9 min 25 s**

Después de grabar: pegar el enlace en la portada del DOCX y reemplazar el QR.