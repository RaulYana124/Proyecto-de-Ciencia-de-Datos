# -*- coding: utf-8 -*-
"""
Pipeline End-to-End de Ciencia de Datos y Modelado de Regresion
Proyecto Integrador - UNA Puno / Ing. Artificial y Ciencia de Datos

Fuente de datos REAL:
  Plataforma Nacional de Datos Abiertos (datosabiertos.gob.pe) - MINSA/CDC.
  Dataset: "Vigilancia epidemiológica de Infecciones Respiratorias Agudas (IRA)"
  Archivo: datos_abiertos_vigilancia_iras_2000_2025.csv (2,340,865 registros).
  Se agregan por año/semana epidemiológica/departamento para modelado.
"""
from __future__ import annotations

import json
from pathlib import Path

import time
import joblib
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch
import numpy as np
import pandas as pd
import yaml
from scipy import stats

from sklearn.compose import ColumnTransformer
from sklearn.ensemble import GradientBoostingRegressor, RandomForestRegressor
from sklearn.inspection import permutation_importance
from sklearn.linear_model import LinearRegression, Ridge
from sklearn.metrics import mean_absolute_error, mean_squared_error, r2_score
from sklearn.model_selection import GridSearchCV, KFold, train_test_split
from sklearn.neighbors import KNeighborsRegressor
from sklearn.neural_network import MLPRegressor
from sklearn.pipeline import Pipeline
from sklearn.preprocessing import OneHotEncoder, StandardScaler
from sklearn.tree import DecisionTreeRegressor

BASE = Path(__file__).resolve().parents[1]
CFG = yaml.safe_load((BASE / "codigo" / "config.yaml").read_text(encoding="utf-8"))
SEED = int(CFG["semilla"])


def rutas():
    for key in ("figuras", "resultados"):
        p = BASE / CFG["rutas"][key]
        p.mkdir(parents=True, exist_ok=True)
    (BASE / "datos").mkdir(parents=True, exist_ok=True)


def safe_mape(y_true, y_pred):
    """MAPE (%) sobre observaciones con valor real > 0 (evita explosión por conteos en cero)."""
    y_true = np.asarray(y_true, dtype=float)
    y_pred = np.asarray(y_pred, dtype=float)
    mask = y_true > 0
    if not np.any(mask):
        return float("nan")
    return float(np.mean(np.abs((y_true[mask] - y_pred[mask]) / y_true[mask])) * 100.0)


def metricas(y_true, y_pred):
    y_true = np.asarray(y_true, dtype=float)
    y_pred = np.asarray(y_pred, dtype=float)
    mse = float(mean_squared_error(y_true, y_pred))
    return {
        "R2": float(r2_score(y_true, y_pred)),
        "MSE": mse,
        "RMSE": float(np.sqrt(mse)),
        "MAE": float(mean_absolute_error(y_true, y_pred)),
        "MAPE": safe_mape(y_true, y_pred),
    }


def cargar_datos():
    df = pd.read_csv(BASE / CFG["rutas"]["datos_modelado"], encoding="utf-8")
    n_leidas = len(df)
    # tipos y normalización
    df["departamento"] = df["departamento"].astype(str).str.strip().str.upper()
    num_cols = [c for c in df.columns if c != "departamento"]
    for c in num_cols:
        df[c] = pd.to_numeric(df[c], errors="coerce")
    n_nulos = int(df.isnull().any(axis=1).sum())
    df = df.dropna().copy()
    fuera_rango = int((~df["semana"].between(1, 53)).sum())
    df = df[df["semana"].between(1, 53)]
    n_dup = int(df.duplicated(subset=["ano", "semana", "departamento"]).sum())
    df = df.drop_duplicates(subset=["ano", "semana", "departamento"]).reset_index(drop=True)
    calidad = {
        "filas_leidas_csv": int(n_leidas),
        "filas_con_nulos_eliminadas": n_nulos,
        "filas_semana_fuera_rango_eliminadas": fuera_rango,
        "duplicados_clave_eliminados": n_dup,
        "filas_validas_finales": int(len(df)),
        "departamentos": int(df["departamento"].nunique()),
        "anio_min": int(df["ano"].min()),
        "anio_max": int(df["ano"].max()),
        "nulos_restantes": int(df.isnull().sum().sum()),
    }
    return df, calidad


def generar_diagrama_flujo(fdir: Path):
    """Diagrama de flujo del framework reproducible (sección 4 de la guía)."""
    fig, ax = plt.subplots(figsize=(10, 7.4))
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 10.5)
    ax.axis("off")

    cajas = [
        (5.0, 9.55, 8.6, 1.15, "1. INGESTA Y PREPARACIÓN (preparar_datos.py)\n"
         "CSV oficial MINSA (2,340,865 filas) → agregado semanal/depto (33,937) → muestra (6,000)"),
        (5.0, 7.85, 8.6, 1.15, "2. VALIDACIÓN Y EDA\n"
         "Tipos · nulos (0) · duplicados por (año, semana, depto) · semanas 1–53\n"
         "Descriptivos · series anuales · estacionalidad · outliers · correlaciones"),
        (5.0, 6.15, 8.6, 1.15, "3. PARTICIÓN Y PREPROCESAMIENTO\n"
         "Train / Val / Test = 70 / 15 / 15 estratificado por cuartiles del target\n"
         "ColumnTransformer: StandardScaler (numéricas) + OneHotEncoder (departamento)"),
        (5.0, 4.45, 8.6, 1.15, "4. MODELADO EN ENTRENAMIENTO (train)\n"
         "RLM · KNNR · DTR · RFR · ANNR · Ridge · GradientBoosting\n"
         "Ajuste de hiperparámetros: GridSearchCV con KFold (k=5), métrica neg_mean_squared_error"),
        (5.0, 2.75, 8.6, 1.15, "5. SELECCIÓN, EVALUACIÓN Y DIAGNÓSTICO\n"
         "Selección del mejor modelo por mayor R² en validación (val)\n"
         "Prueba (test): R², MSE, RMSE, MAE, MAPE · residuos (Q-Q, BP, normalidad) · importancia"),
        (5.0, 1.05, 8.8, 0.95, "ARTEFACTOS Y REPORTE\n"
         "modelo_final_*.joblib · métricas_consolidadas.csv · predicciones · figuras PNG · informe DOCX"),
    ]
    for x, y, w, hgt, txt in cajas:
        box = FancyBboxPatch((x - w / 2, y - hgt / 2), w, hgt,
                             boxstyle="round,pad=0.06", linewidth=1.2,
                             edgecolor="#1F3B63", facecolor="#DDEBF7")
        ax.add_patch(box)
        ax.text(x, y, txt, ha="center", va="center", fontsize=8.2, color="#10243E")

    for (_, y1, _, h1, _), (_, y2, _, h2, _) in zip(cajas[:-1], cajas[1:]):
        ax.annotate("", xy=(5.0, y2 + h2 / 2), xytext=(5.0, y1 - h1 / 2),
                    arrowprops=dict(arrowstyle="-|>", mutation_scale=14, color="#1F3B63", lw=1.5))

    fig.tight_layout()
    fig.savefig(fdir / "fig_flujo_pipeline.png", dpi=160)
    plt.close(fig)


def hacer_figuras(df: pd.DataFrame):
    fdir = BASE / CFG["rutas"]["figuras"]

    # Fig 1: serie nacional anual (agregada desde datos reales)
    anual = df.groupby("ano").agg(
        ira_no_neumonia=("ira_no_neumonia", "sum"),
        neumonias_men5=("neumonias_men5", "sum"),
        hospitalizados_men5=("hospitalizados_men5", "sum"),
    ).reset_index()
    fig, ax = plt.subplots(figsize=(9, 4.5))
    ax.plot(anual["ano"], anual["neumonias_men5"], marker="o", color="#c0392b", label="Neumonías <5 años")
    ax.plot(anual["ano"], anual["hospitalizados_men5"], marker="s", color="#4878a8", label="Hospitalizados <5 años")
    ax.set_title("Neumonías y hospitalizaciones por IRA en menores de 5 años (Perú, muestra MINSA)")
    ax.set_xlabel("Año")
    ax.set_ylabel("Casos (suma semanal departamental en muestra)")
    ax.legend(fontsize=8)
    ax.grid(alpha=0.3)
    fig.text(0.01, 0.01, "Fuente: MINSA/CDC - Datos Abiertos (vigilancia IRA 2000-2025). Agregado sobre muestra estratificada.", fontsize=7)
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(fdir / "fig01_serie_anual.png", dpi=160)
    plt.close(fig)

    # Fig 2: distribución target
    fig, ax = plt.subplots(figsize=(7.5, 4.2))
    ax.hist(df["neumonias_men5"], bins=50, color="#4878a8", edgecolor="white")
    ax.axvline(df["neumonias_men5"].mean(), color="#c0392b", ls="--", label=f"Media = {df['neumonias_men5'].mean():.2f}")
    ax.axvline(df["neumonias_men5"].median(), color="#2e7d32", ls=":", label=f"Mediana = {df['neumonias_men5'].median():.2f}")
    ax.set_title("Distribución de neumonías en menores de 5 años (variable objetivo)")
    ax.set_xlabel("Neumonías <5 años (conteo semanal por departamento)")
    ax.set_ylabel("Frecuencia")
    ax.legend()
    fig.text(0.01, 0.01, "Fuente: MINSA/CDC - Datos Abiertos. n=6,000 registros (muestra estratificada por departamento).", fontsize=7)
    fig.tight_layout(rect=(0, 0.05, 1, 1))
    fig.savefig(fdir / "fig02_distribucion_target.png", dpi=160)
    plt.close(fig)

    # Fig 3: estacionalidad (por mes)
    mensual = df.groupby("mes_aprox")["neumonias_men5"].mean().reindex(range(1,13))
    fig, ax = plt.subplots(figsize=(7.5, 4))
    ax.bar(mensual.index.astype(str), mensual.values, color=["#4878a8" if m not in [5,6,7,8] else "#c0392b" for m in mensual.index])
    ax.set_title("Promedio de neumonías <5 años por mes (estacionalidad)")
    ax.set_xlabel("Mes aproximado (derivado de semana epidemiológica)")
    ax.set_ylabel("Promedio de casos")
    ax.grid(axis="y", alpha=0.3)
    fig.text(0.01, 0.01, "Rojo: meses de mayor circulación respiratoria (mayo-agosto). Fuente: MINSA/CDC Datos Abiertos.", fontsize=7)
    fig.tight_layout(rect=(0, 0.05, 1, 1))
    fig.savefig(fdir / "fig03_estacionalidad.png", dpi=160)
    plt.close(fig)

    # Fig 4: top departamentos
    top = df.groupby("departamento")["neumonias_men5"].mean().sort_values(ascending=True).tail(15)
    fig, ax = plt.subplots(figsize=(8.5, 5))
    ax.barh(top.index, top.values, color="#4878a8")
    ax.set_title("Promedio semanal de neumonías <5 años por departamento (Top 15)")
    ax.set_xlabel("Promedio de casos")
    fig.text(0.01, 0.01, "Fuente: MINSA/CDC - Datos Abiertos. Promedios sobre la muestra estratificada.", fontsize=7)
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(fdir / "fig04_departamentos.png", dpi=160)
    plt.close(fig)

    # Fig 5: correlaciones
    num = df.select_dtypes(include=[np.number])
    cols = ["ano","semana","mes_aprox","es_invierno_andino","ira_no_neumonia","neumonias_men5","neumonias_60mas","hospitalizados_men5","hospitalizados_60mas","defunciones_men5","defunciones_60mas"]
    cols = [c for c in cols if c in num.columns]
    corr = num[cols].corr()
    fig, ax = plt.subplots(figsize=(9, 7))
    im = ax.imshow(corr, cmap="coolwarm", vmin=-1, vmax=1)
    ax.set_xticks(range(len(cols)))
    ax.set_xticklabels(cols, rotation=90, fontsize=7)
    ax.set_yticks(range(len(cols)))
    ax.set_yticklabels(cols, fontsize=7)
    for i in range(len(cols)):
        for j in range(len(cols)):
            ax.text(j, i, f"{corr.iloc[i,j]:.2f}", ha="center", va="center", fontsize=5.5)
    fig.colorbar(im, ax=ax, fraction=0.046)
    ax.set_title("Matriz de correlación (variables numéricas)")
    fig.tight_layout()
    fig.savefig(fdir / "fig05_correlaciones.png", dpi=160)
    plt.close(fig)

    # Fig 6: boxplot por trimestre
    fig, ax = plt.subplots(figsize=(7, 4))
    data = [df.loc[df["trimestre"]==t, "neumonias_men5"] for t in [1,2,3,4]]
    ax.boxplot(data, tick_labels=["T1 (ene-mar)", "T2 (abr-jun)", "T3 (jul-sep)", "T4 (oct-dic)"], showfliers=False)
    ax.set_title("Neumonías <5 años por trimestre")
    ax.set_ylabel("Casos semanales por departamento")
    fig.text(0.01, 0.01, "Fuente: MINSA/CDC - Datos Abiertos. Valores atípicos ocultos para legibilidad.", fontsize=7)
    fig.tight_layout(rect=(0, 0.05, 1, 1))
    fig.savefig(fdir / "fig06_box_trimestre.png", dpi=160)
    plt.close(fig)

    return anual


def construir_modelos():
    modelos = {
        "RLM": (LinearRegression(), {}),
        "KNNR": (KNeighborsRegressor(), {"modelo__n_neighbors": [5, 15, 31]}),
        "DTR": (DecisionTreeRegressor(random_state=SEED), {
            "modelo__max_depth": [5, 10, None], "modelo__min_samples_leaf": [2, 10]}),
        "RFR": (RandomForestRegressor(n_estimators=150, random_state=SEED, n_jobs=1), {
            "modelo__max_depth": [10, None], "modelo__min_samples_leaf": [1, 5]}),
        "ANNR": (MLPRegressor(hidden_layer_sizes=(64, 32), max_iter=800, random_state=SEED, early_stopping=True), {
            "modelo__alpha": [1e-4, 1e-3], "modelo__learning_rate_init": [0.001, 0.01]}),
        "Ridge": (Ridge(random_state=SEED), {"modelo__alpha": [0.1, 1.0, 10.0, 100.0]}),
        "GradientBoosting": (GradientBoostingRegressor(random_state=SEED), {
            "modelo__n_estimators": [100, 200], "modelo__learning_rate": [0.05, 0.1], "modelo__max_depth": [3, 5]}),
    }
    return modelos


def correr_experimento(df, target, features, etiqueta):
    X = df[features].copy()
    y = df[target].astype(float).copy()
    num = [c for c in X.columns if pd.api.types.is_numeric_dtype(X[c])]
    cat = [c for c in X.columns if c not in num]

    pre = ColumnTransformer([
        ("num", StandardScaler(), num),
        ("cat", OneHotEncoder(handle_unknown="ignore", sparse_output=False), cat),
    ])

    # Partición estratificada por cuartiles del target para preservar distribución (70/15/15)
    bins = np.quantile(y, [0, 0.25, 0.5, 0.75, 1.0])
    bins = np.unique(bins)
    if len(bins) < 3:
        estratos = pd.qcut(y.rank(method="first"), q=4, labels=False)
    else:
        estratos = pd.cut(y, bins=bins, include_lowest=True, labels=False)
    X_tr, X_temp, y_tr, y_temp, e_tr, e_temp = train_test_split(
        X, y, estratos, test_size=1 - float(CFG["split"]["train"]),
        random_state=SEED, stratify=estratos
    )
    frac = float(CFG["split"]["val"]) / (float(CFG["split"]["val"]) + float(CFG["split"]["test"]))
    X_val, X_test, y_val, y_test = train_test_split(
        X_temp, y_temp, test_size=frac, random_state=SEED, stratify=e_temp
    )

    resultados = []
    ajustes = {}
    ajustados = {}
    predicciones = {}
    modelos = construir_modelos()
    cv = KFold(n_splits=int(CFG["cv_folds"]), shuffle=True, random_state=SEED)

    for nombre in CFG["modelos"]:
        est, grid = modelos[nombre]
        pipe = Pipeline([("pre", pre), ("modelo", est)])
        if grid:
            buscador = GridSearchCV(pipe, grid, cv=cv, scoring="neg_mean_squared_error", n_jobs=1)
            buscador.fit(X_tr, y_tr)
            mejor = buscador.best_estimator_
            ajustes[nombre] = {k.replace("modelo__", ""): v for k, v in buscador.best_params_.items()}
        else:
            mejor = pipe.fit(X_tr, y_tr)
            ajustes[nombre] = {}
        p_val = mejor.predict(X_val)
        p_test = mejor.predict(X_test)
        ajustados[nombre] = mejor
        predicciones[nombre] = {"real": y_test.to_numpy(), "pred": p_test}
        fila = {"experimento": etiqueta, "modelo": nombre}
        fila.update({f"val_{k}": v for k, v in metricas(y_val, p_val).items()})
        fila.update({f"test_{k}": v for k, v in metricas(y_test, p_test).items()})
        resultados.append(fila)
        print(f"  [{etiqueta}] {nombre}: R2_val={fila['val_R2']:.4f} R2_test={fila['test_R2']:.4f} RMSE={fila['test_RMSE']:.3f}")

    res_df = pd.DataFrame(resultados)
    # Selección del mejor modelo por validación (el conjunto de prueba no interviene en la elección)
    mejor_nombre = res_df.loc[res_df["val_R2"].idxmax(), "modelo"]
    final = ajustados[mejor_nombre]

    ypred = final.predict(X_test)
    resid = y_test.to_numpy() - ypred
    fdir = BASE / CFG["rutas"]["figuras"]

    # Predicho vs real
    fig, ax = plt.subplots(figsize=(5.5, 5))
    ax.scatter(y_test, ypred, alpha=0.35, color="#4878a8", s=12)
    lo = float(min(y_test.min(), ypred.min())); hi = float(max(y_test.max(), ypred.max()))
    ax.plot([lo, hi], [lo, hi], "r--", lw=1)
    ax.set_xlabel("Valor real"); ax.set_ylabel("Predicho")
    ax.set_title(f"Predicción vs real - {mejor_nombre} ({etiqueta})")
    fig.text(0.01, 0.01, "Fuente: MINSA/CDC Datos Abiertos. Modelo entrenado sobre muestra estratificada.", fontsize=7)
    fig.tight_layout(rect=(0, 0.05, 1, 1))
    fig.savefig(fdir / f"fig_pred_real_{etiqueta}.png", dpi=160)
    plt.close(fig)

    # Residuos
    fig, axes = plt.subplots(1, 3, figsize=(13, 3.8))
    axes[0].scatter(ypred, resid, alpha=0.3, color="#4878a8", s=10); axes[0].axhline(0, color="r", ls="--")
    axes[0].set_xlabel("Predicho"); axes[0].set_ylabel("Residuo"); axes[0].set_title("Residuos vs predicho")
    axes[1].hist(resid, bins=30, color="#4878a8", edgecolor="white"); axes[1].set_title("Histograma de residuos")
    stats.probplot(resid, dist="norm", plot=axes[2]); axes[2].set_title("Q-Q normal")
    fig.suptitle(f"Diagnóstico de residuos - {mejor_nombre} ({etiqueta})")
    fig.text(0.01, 0.01, "Fuente: MINSA/CDC Datos Abiertos.", fontsize=7)
    fig.tight_layout(rect=(0, 0.05, 1, 1))
    fig.savefig(fdir / f"fig_residuos_{etiqueta}.png", dpi=160)
    plt.close(fig)

    # Breusch-Pagan simplificado
    aux = np.column_stack([np.ones(len(ypred)), ypred])
    beta, *_ = np.linalg.lstsq(aux, resid ** 2, rcond=None)
    r2_aux = 1 - np.sum((resid ** 2 - aux @ beta) ** 2) / np.sum((resid ** 2 - np.mean(resid ** 2)) ** 2)
    lm = len(ypred) * r2_aux
    bp_p = float(stats.chi2.sf(lm, 1))
    norm_k2, norm_p = stats.normaltest(resid)
    norm_k2, norm_p = float(norm_k2), float(norm_p)

    # Error por segmento (departamento top y otros)
    seg = X_test["departamento"].to_numpy()
    tab_segmentos = (pd.DataFrame({"segmento": seg, "ae": np.abs(resid), "y": y_test.to_numpy()})
                     .groupby("segmento").agg(n=("ae","count"), mae=("ae","mean"), media_real=("y","mean"))
                     .reset_index().sort_values("mae", ascending=False))

    # Importancia por permutación
    imp = permutation_importance(final, X_test, y_test, n_repeats=8, random_state=SEED, scoring="neg_mean_squared_error")
    # permutation_importance permuta columnas de X_test (variables originales de entrada)
    feat_names = list(X_test.columns)
    imp_df = (pd.DataFrame({"variable": feat_names, "importancia": imp.importances_mean})
              .sort_values("importancia", ascending=False).head(15).reset_index(drop=True))
    fig, ax = plt.subplots(figsize=(8.5, 5))
    ax.barh(imp_df["variable"][::-1], imp_df["importancia"][::-1], color="#4878a8")
    ax.axvline(0, color="#555555", lw=0.8)
    ax.set_xlabel("Aumento del MSE al permutar la variable")
    ax.set_title(f"Importancia de variables - {mejor_nombre} ({etiqueta})")
    fig.text(0.01, 0.01, "Fuente: MINSA/CDC Datos Abiertos. Permutation importance sobre conjunto de prueba.", fontsize=7)
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(fdir / f"fig_importancia_{etiqueta}.png", dpi=160)
    plt.close(fig)

    # Comparativa
    fig, ax = plt.subplots(figsize=(10, 4.2))
    x = np.arange(len(res_df)); w = 0.35
    ax.bar(x - w / 2, res_df["test_R2"], w, label="R² test", color="#4878a8")
    ax.bar(x + w / 2, res_df["test_RMSE"] / res_df["test_RMSE"].max(), w, label="RMSE test (escalado)", color="#e08e0b")
    ax.set_xticks(x); ax.set_xticklabels(res_df["modelo"], rotation=30, ha="right")
    ax.legend(); ax.set_title(f"Comparativa de modelos ({etiqueta})")
    ax.grid(axis="y", alpha=0.25)
    fig.text(0.01, 0.01, "Fuente: MINSA/CDC Datos Abiertos.", fontsize=7)
    fig.tight_layout(rect=(0, 0.05, 1, 1))
    fig.savefig(fdir / f"fig_comparativa_{etiqueta}.png", dpi=160)
    plt.close(fig)

    joblib.dump(final, BASE / CFG["rutas"]["resultados"] / f"modelo_final_{etiqueta}.joblib")
    pd.DataFrame(predicciones[mejor_nombre]).to_csv(BASE / CFG["rutas"]["resultados"] / f"predicciones_{etiqueta}.csv", index=False)
    tab_segmentos.to_csv(BASE / CFG["rutas"]["resultados"] / f"error_por_segmento_{etiqueta}.csv", index=False)
    imp_df.to_csv(BASE / CFG["rutas"]["resultados"] / f"importancia_{etiqueta}.csv", index=False)

    return {
        "metricas": res_df,
        "mejor_modelo": mejor_nombre,
        "ajustes": ajustes,
        "n_train": len(X_tr), "n_val": len(X_val), "n_test": len(X_test),
        "bp_lm": float(lm), "bp_p": bp_p,
        "norm_k2": norm_k2, "norm_p": norm_p,
        "ceros_total_pct": float((y == 0).mean() * 100),
        "ceros_val_pct": float((y_val == 0).mean() * 100),
        "ceros_test_pct": float((y_test == 0).mean() * 100),
        "criterio_seleccion": "mayor R2 en validacion",
        "resumen": {
            "media_objetivo": float(df[target].mean()),
            "mediana_objetivo": float(df[target].median()),
            "std_objetivo": float(df[target].std()),
            "min_objetivo": float(df[target].min()),
            "max_objetivo": float(df[target].max()),
        },
    }


def main():
    t0 = time.perf_counter()
    rutas()
    df, calidad = cargar_datos()
    anual = hacer_figuras(df)
    generar_diagrama_flujo(BASE / CFG["rutas"]["figuras"])

    todo = []
    info = {}
    for etiqueta, target, features in [
        ("neumonias_men5", CFG["target_primary"], CFG["features_primary"]),
        ("hospitalizados_men5", CFG["target_secondary"], CFG["features_secondary"]),
    ]:
        print(f"\n== Experimento: {etiqueta} ==")
        out = correr_experimento(df, target, features, etiqueta)
        todo.append(out["metricas"])
        info[etiqueta] = {k: v for k, v in out.items() if k != "metricas"}

    pd.concat(todo, ignore_index=True).to_csv(BASE / CFG["rutas"]["resultados"] / "metricas_consolidadas.csv", index=False)
    elapsed = time.perf_counter() - t0
    resumen = {
        "semilla": SEED,
        "n_muestras": int(len(df)),
        "fuente": "MINSA/CDC - Plataforma Nacional de Datos Abiertos (datosabiertos.gob.pe). Vigilancia epidemiológica IRA 2000-2025.",
        "archivo_fuente": CFG["rutas"]["datos_modelado"],
        "archivo_agregado": CFG["rutas"]["datos_completo"],
        "csv_crudo_no_versionado": CFG["rutas"]["datos_crudos"] + " (141.6 MB; se descarga con preparar_datos.py --descargar)",
        "url_crudo": CFG.get("url_crudo"),
        "pagina_fuente": CFG.get("pagina_fuente"),
        "sha256_crudo": CFG.get("sha256_crudo"),
        "calidad_datos": calidad,
        "criterio_seleccion_modelo": "Mayor R² en validación; hiperparámetros por GridSearchCV (k=5) dentro de train.",
        "tiempo_ejecucion_seg": round(elapsed, 2),
        "experimentos": info,
    }
    (BASE / CFG["rutas"]["resultados"] / "resumen.json").write_text(json.dumps(resumen, indent=2, ensure_ascii=False), encoding="utf-8")
    anual.to_csv(BASE / CFG["rutas"]["resultados"] / "serie_anual_resumen.csv", index=False)
    print("\nArtefactos guardados en:", BASE / CFG["rutas"]["resultados"])


if __name__ == "__main__":
    main()
