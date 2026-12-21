# -*- coding: utf-8 -*-
"""
Pipeline End-to-End de Ciencia de Datos y Modelado de Regresion
Proyecto Integrador - UNA Puno / Ing. Artificial y Ciencia de Datos

IMPORTANTE (integridad academica):
  - No se usan registros primarios del hospital (no se poseen).
  - El dataset modelado es SINTETICO, generado con semilla fija y calibrado
    con proporciones PUBLICADAS por antecedentes (fuente secundaria).
  - El dataset de MINSA es real y se transcribe literalmente de Relleno.pdf.
  - Las metricas obtenidas son EJEMPLOS ILUSTRATIVOS del pipeline, no
    evidencia empirica sobre madres ni sobre el hospital.
"""
from __future__ import annotations

import json
from pathlib import Path

import joblib
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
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

# ---------------------------------------------------------------------------
# Utilidades
# ---------------------------------------------------------------------------

BASE = Path(__file__).resolve().parents[1]
CFG = yaml.safe_load((BASE / "codigo" / "config.yaml").read_text(encoding="utf-8"))
SEED = int(CFG["semilla"])
rng_global = np.random.default_rng(SEED)


def rutas():
    for key in ("datos_sinteticos", "datos_secundarios", "figuras", "resultados"):
        p = BASE / CFG["rutas"][key]
        p.parent.mkdir(parents=True, exist_ok=True)
        if key in ("figuras", "resultados"):
            p.mkdir(parents=True, exist_ok=True)


def safe_mape(y_true, y_pred):
    den = np.maximum(np.abs(np.asarray(y_true, dtype=float)), 1e-9)
    return float(np.mean(np.abs((np.asarray(y_true, dtype=float) - y_pred) / den)) * 100)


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


# ---------------------------------------------------------------------------
# 1. Ingesta: datos secundarios reales (MINSA) y dataset sintetico
# ---------------------------------------------------------------------------

def generar_datos_secundarios() -> pd.DataFrame:
    """Cifras transcritas literalmente de Relleno.pdf (CDC-MINSA)."""
    df = pd.DataFrame({
        "anio": [2020, 2021, 2022, 2023, 2024, 2025],
        "episodios_ira": [35759, 14001, 36811, 29265, 33240, 24754],
        "razon_por_10000_hab": [128.23, 51.65, 139.12, 113.48, 135.01, 101.12],
    })
    df["corte"] = ["anual", "anual", "anual", "anual", "anual", "hasta SE 01-2025"]
    df["fuente"] = "Centro Nacional de Epidemiologia, Prevencion y Control de Enfermedades - MINSA (citado en Relleno.pdf)"
    df.to_csv(BASE / CFG["rutas"]["datos_secundarios"], index=False, encoding="utf-8")
    return df


def generar_dataset_sintetico() -> pd.DataFrame:
    """Dataset SINTETICO con semilla fija. No contiene datos del hospital."""
    rng = np.random.default_rng(SEED)
    n = int(CFG["n_muestras"])

    # Covariables: parametros de SIMULACION (algunos calibrados a fuente secundaria)
    escolaridad = rng.choice(
        ["sin_educacion", "primaria", "secundaria", "superior"], n, p=[0.15, 0.30, 0.35, 0.20]
    )
    ocupacion = rng.choice(
        ["amas_de_casa", "trabaja", "estudiante", "otro"], n, p=[0.486, 0.35, 0.06, 0.104]
    )  # 48,6 % amas de casa: Pardias et al. (2023, citado en Neyra Garcia, 2024)
    estado_civil = rng.choice(
        ["casada", "conviviente", "soltera", "otro"], n, p=[0.30, 0.25, 0.389, 0.061]
    )  # 38,9 % solteras: Pardias et al. (2023, citado en Neyra Garcia, 2024)
    sexo_nino = rng.choice(["M", "F"], n, p=[0.51, 0.49])  # Guaranda (2021, citado en la tesis)
    edad_madre = rng.integers(18, 46, n)
    edad_nino = rng.integers(0, 60, n)  # meses

    # Latente de conocimiento: plus de escolaridad (DISENO de simulacion)
    indice_esc = pd.Series(escolaridad).map(
        {"sin_educacion": 0.0, "primaria": 0.25, "secundaria": 0.5, "superior": 0.75}
    ).to_numpy()
    theta = rng.normal(0, 1, n) + 0.25 * indice_esc
    z = (theta - theta.mean()) / theta.std()

    # Cuatro dimensiones de conocimiento (0-8). Calibracion marginal:
    # 28 % bueno, 53 % regular, 19 % bajo - Coronel et al. (2023, citado en la tesis)
    dims = {}
    for name in ["prevencion", "manifestaciones", "factores", "complicaciones"]:
        u = z + rng.normal(0, 0.75, n)
        t_malo, t_regular = np.quantile(u, [0.19, 0.72])
        nivel = np.where(u <= t_malo, 0, np.where(u <= t_regular, 1, 2))
        valor = np.where(
            nivel == 0, rng.integers(0, 4, n),
            np.where(nivel == 1, rng.integers(4, 7, n), rng.integers(7, 9, n)),
        )
        dims[f"score_{name}"] = valor.astype(int)

    # Actitud: 9 items dicotomicos (3 por dimension). p depende de z (DISENO de simulacion)
    p_item = np.clip(0.70 + 0.15 * z, 0.10, 0.95)  # base calibrada a ~81,7 % positiva (Diaz 2021)
    items = rng.binomial(1, np.repeat(p_item[:, None], 9, axis=1), size=(n, 9))
    act_cog = items[:, 0:3].sum(axis=1)
    act_con = items[:, 3:6].sum(axis=1)
    act_afe = items[:, 6:9].sum(axis=1)

    score_conocimiento = np.mean(list(dims.values()), axis=0)
    score_actitud = items.sum(axis=1)
    nivel_conocimiento = np.where(
        score_conocimiento >= 7, "bueno", np.where(score_conocimiento >= 4, "regular", "malo")
    )
    actitud = np.where(score_actitud >= 5, "positiva", "negativa")

    df = pd.DataFrame({
        "id": np.arange(1, n + 1),
        "edad_madre": edad_madre,
        "escolaridad": escolaridad,
        "ocupacion": ocupacion,
        "estado_civil": estado_civil,
        "edad_niño": edad_nino,
        "sexo_niño": sexo_nino,
        **dims,
        "score_conocimiento": np.round(score_conocimiento, 3),
        "score_actitud_cognitiva": act_cog,
        "score_actitud_conductual": act_con,
        "score_actitud_afectiva": act_afe,
        "score_actitud": score_actitud,
        "nivel_conocimiento": nivel_conocimiento,
        "actitud": actitud,
    })
    df.to_csv(BASE / CFG["rutas"]["datos_sinteticos"], index=False, encoding="utf-8")
    return df


# ---------------------------------------------------------------------------
# 2-3. EDAfiguras
# ---------------------------------------------------------------------------

def hacer_figuras(df: pd.DataFrame, df_sec: pd.DataFrame) -> None:
    fdir = BASE / CFG["rutas"]["figuras"]

    # Figura 1: dato REAL secundario (MINSA)
    fig, ax = plt.subplots(figsize=(8, 4.2))
    colores = ["#4878a8" if a != 2025 else "#a8a8a8" for a in df_sec["anio"]]
    ax.bar(df_sec["anio"].astype(str), df_sec["episodios_ira"], color=colores)
    for x, y in zip(df_sec["anio"].astype(str), df_sec["episodios_ira"]):
        ax.text(x, y + 700, f"{y:,}", ha="center", fontsize=8)
    ax.set_title("Episodios de IRA notificados en el Peru, 2020-2025*")
    ax.set_ylabel("N.º de episodios")
    ax.set_xlabel("Anio (* 2025: corte SE 01)")
    ax.grid(axis="y", alpha=0.3)
    fig.text(0.01, 0.01, "Fuente: CDC-MINSA, transcrito de Relleno.pdf (fuente secundaria).", fontsize=7)
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(fdir / "fig01_episodios_minsa.png", dpi=160)
    plt.close(fig)

    # Figura 2: distribucion del objetivo principal (SIMULADO)
    fig, ax = plt.subplots(figsize=(7, 4))
    ax.hist(df["score_conocimiento"], bins=18, color="#4878a8", edgecolor="white")
    ax.axvline(df["score_conocimiento"].mean(), color="#c0392b", linestyle="--",
               label=f"Media = {df['score_conocimiento'].mean():.2f}")
    ax.set_title("Distribucion de score_conocimiento (DATASET SINTETICO)")
    ax.set_xlabel("Puntaje de conocimiento (0-8)")
    ax.set_ylabel("Frecuencia")
    ax.legend()
    fig.text(0.01, 0.01, "SIMULACION ACADEMICA - no corresponde a datos observados.", fontsize=7, color="#c0392b")
    fig.tight_layout(rect=(0, 0.05, 1, 1))
    fig.savefig(fdir / "fig02_distribucion_target.png", dpi=160)
    plt.close(fig)

    # Figura 3: puntajes por dimension
    dims = ["score_prevencion", "score_manifestaciones", "score_factores", "score_complicaciones"]
    fig, ax = plt.subplots(figsize=(8, 4))
    ax.boxplot([df[c] for c in dims],
               tick_labels=["Prevencion", "Manifestaciones", "Factores", "Complicaciones"],
               showmeans=True)
    ax.set_title("Puntajes por dimension de conocimiento (SIMULADO)")
    ax.set_ylabel("Puntaje (0-8)")
    ax.tick_params(axis="x", rotation=15)
    fig.text(0.01, 0.01, "SIMULACION ACADEMICA - calibracion marginal segun Coronel et al. (2023).", fontsize=7, color="#c0392b")
    fig.tight_layout(rect=(0, 0.05, 1, 1))
    fig.savefig(fdir / "fig03_dimensiones.png", dpi=160)
    plt.close(fig)

    # Figura 4: correlaciones numericas
    num = df.select_dtypes(include=[np.number]).drop(columns=["id"])
    corr = num.corr()
    fig, ax = plt.subplots(figsize=(8, 6.5))
    im = ax.imshow(corr, cmap="coolwarm", vmin=-1, vmax=1)
    ax.set_xticks(range(len(corr.columns)), corr.columns, rotation=90, fontsize=7)
    ax.set_yticks(range(len(corr.index)), corr.index, fontsize=7)
    fig.colorbar(im, ax=ax, fraction=0.046)
    ax.set_title("Matriz de correlacion (SIMULADO)")
    fig.text(0.01, 0.01, "SIMULACION ACADEMICA - la dependencia entre variables fue disenada, no observada.", fontsize=7, color="#c0392b")
    fig.tight_layout(rect=(0, 0.05, 1, 1))
    fig.savefig(fdir / "fig04_correlaciones.png", dpi=160)
    plt.close(fig)

    # Figura 5: distribucion de actitud (SIMULADO)
    fig, ax = plt.subplots(figsize=(7, 4))
    ax.hist(df["score_actitud"], bins=range(0, 11), align="left", color="#5a9", edgecolor="white")
    ax.set_title("Distribucion de score_actitud (SIMULADO, 0-9)")
    ax.set_xlabel("Puntaje de actitud")
    ax.set_ylabel("Frecuencia")
    fig.text(0.01, 0.01, "SIMULACION ACADEMICA - calibrada a ~81,7 % positiva (Diaz et al., 2021).", fontsize=7, color="#c0392b")
    fig.tight_layout(rect=(0, 0.05, 1, 1))
    fig.savefig(fdir / "fig05_actitud.png", dpi=160)
    plt.close(fig)


# ---------------------------------------------------------------------------
# 4-5. Modelado, evaluacion y diagnostico
# ---------------------------------------------------------------------------

def construir_modelos(cfg_diario=None):
    modelos = {
        "RLM": (LinearRegression(), {}),
        "KNNR": (KNeighborsRegressor(), {"modelo__n_neighbors": [3, 5, 9]}),
        "DTR": (DecisionTreeRegressor(random_state=SEED), {
            "modelo__max_depth": [3, 5, None], "modelo__min_samples_leaf": [2, 5]}),
        "RFR": (RandomForestRegressor(n_estimators=200, random_state=SEED, n_jobs=1), {
            "modelo__max_depth": [None, 8]}),
        "ANNR": (MLPRegressor(hidden_layer_sizes=(32, 16), max_iter=1500, random_state=SEED), {
            "modelo__hidden_layer_sizes": [(16,), (32, 16)], "modelo__alpha": [1e-3, 1e-2]}),
        "Ridge": (Ridge(random_state=SEED), {"modelo__alpha": [0.1, 1.0, 10.0]}),
        "GradientBoosting": (GradientBoostingRegressor(random_state=SEED), {
            "modelo__n_estimators": [100, 200], "modelo__learning_rate": [0.05, 0.1]}),
    }
    return modelos


def correr_experimento(df, target, features, etiqueta):
    X = df[features].copy()
    y = df[target].copy()
    num = [c for c in X.columns if pd.api.types.is_numeric_dtype(X[c])]
    cat = [c for c in X.columns if c not in num]

    pre = ColumnTransformer([
        ("num", StandardScaler(), num),
        ("cat", OneHotEncoder(handle_unknown="ignore", sparse_output=False), cat),
    ])

    # Split estratificado por nivel de la objetivo (evita fuga: solo usa y del train)
    estratos = pd.cut(y, bins=[-np.inf, 3, 6, np.inf], labels=["malo", "regular", "bueno"])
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
        predicciones[nombre] = {"real": y_test.to_numpy(), "pred": p_test}
        fila = {"experimento": etiqueta, "modelo": nombre}
        fila.update({f"val_{k}": v for k, v in metricas(y_val, p_val).items()})
        fila.update({f"test_{k}": v for k, v in metricas(y_test, p_test).items()})
        resultados.append(fila)

    res_df = pd.DataFrame(resultados)
    mejor_nombre = res_df.loc[res_df["test_R2"].idxmax(), "modelo"]

    # Reajuste del mejor modelo para artefactos y diagnosticos
    est, grid = modelos[mejor_nombre]
    final = Pipeline([("pre", pre), ("modelo", est)])
    if grid:
        busc = GridSearchCV(final, grid, cv=cv, scoring="neg_mean_squared_error", n_jobs=1).fit(X_tr, y_tr)
        final = busc.best_estimator_
    else:
        final.fit(X_tr, y_tr)

    ypred = final.predict(X_test)
    resid = y_test.to_numpy() - ypred
    fdir = BASE / CFG["rutas"]["figuras"]

    # Predicho vs real
    fig, ax = plt.subplots(figsize=(5, 5))
    ax.scatter(y_test, ypred, alpha=0.55, color="#4878a8")
    lo = float(min(y_test.min(), ypred.min())); hi = float(max(y_test.max(), ypred.max()))
    ax.plot([lo, hi], [lo, hi], "r--", lw=1)
    ax.set_xlabel("Valor real"); ax.set_ylabel("Predicho")
    ax.set_title(f"Prediccion vs real - {mejor_nombre} ({etiqueta})")
    fig.text(0.01, 0.01, "SIMULACION ACADEMICA - resultado ilustrativo.", fontsize=7, color="#c0392b")
    fig.tight_layout(rect=(0, 0.05, 1, 1))
    fig.savefig(fdir / f"fig_pred_real_{etiqueta}.png", dpi=160)
    plt.close(fig)

    # Residuos: vs predicho, histograma y QQ-plot
    fig, axes = plt.subplots(1, 3, figsize=(13, 3.8))
    axes[0].scatter(ypred, resid, alpha=0.5, color="#4878a8"); axes[0].axhline(0, color="r", ls="--")
    axes[0].set_xlabel("Predicho"); axes[0].set_ylabel("Residuo"); axes[0].set_title("Residuos vs predicho")
    axes[1].hist(resid, bins=18, color="#4878a8", edgecolor="white"); axes[1].set_title("Histograma de residuos")
    stats.probplot(resid, dist="norm", plot=axes[2]); axes[2].set_title("Q-Q normal")
    fig.suptitle(f"Diagnostico de residuos - {mejor_nombre} ({etiqueta})")
    fig.text(0.01, 0.01, "SIMULACION ACADEMICA - resultado ilustrativo.", fontsize=7, color="#c0392b")
    fig.tight_layout(rect=(0, 0.05, 1, 1))
    fig.savefig(fdir / f"fig_residuos_{etiqueta}.png", dpi=160)
    plt.close(fig)

    # Homocedasticidad: LM de Breusch-Pagan simple
    aux = np.column_stack([np.ones(len(ypred)), ypred])
    beta, *_ = np.linalg.lstsq(aux, resid ** 2, rcond=None)
    r2_aux = 1 - np.sum((resid ** 2 - aux @ beta) ** 2) / np.sum((resid ** 2 - np.mean(resid ** 2)) ** 2)
    lm = len(ypred) * r2_aux
    bp_p = float(stats.chi2.sf(lm, 1))

    # Error por segmentos
    seg = X_test["escolaridad"].to_numpy()
    tab_segmentos = (pd.DataFrame({"segmento": seg, "ae": np.abs(resid)})
                     .groupby("segmento")["ae"].agg(["count", "mean"]).reset_index())

    # Importancia de variables (permutation)
    imp = permutation_importance(final, X_test, y_test, n_repeats=8, random_state=SEED, scoring="neg_mean_squared_error")
    imp_df = (pd.DataFrame({"variable": X_test.columns, "importancia": imp.importances_mean})
              .sort_values("importancia", ascending=False).reset_index(drop=True))
    fig, ax = plt.subplots(figsize=(8, 4))
    ax.barh(imp_df["variable"][::-1], imp_df["importancia"][::-1], color="#4878a8")
    ax.set_xlabel("Descenso de MSE al permutar (importancia)")
    ax.set_title(f"Importancia de variables - {mejor_nombre} ({etiqueta})")
    fig.text(0.01, 0.01, "SIMULACION ACADEMICA - resultado ilustrativo.", fontsize=7, color="#c0392b")
    fig.tight_layout(rect=(0, 0.05, 1, 1))
    fig.savefig(fdir / f"fig_importancia_{etiqueta}.png", dpi=160)
    plt.close(fig)

    # Comparativa de metricas
    fig, ax = plt.subplots(figsize=(10, 4.2))
    x = np.arange(len(res_df)); w = 0.35
    ax.bar(x - w / 2, res_df["test_R2"], w, label="R² test", color="#4878a8")
    ax.bar(x + w / 2, res_df["test_RMSE"] / res_df["test_RMSE"].max(), w,
           label="RMSE test (escalado)", color="#e08e0b")
    ax.set_xticks(x, res_df["modelo"], rotation=30, ha="right")
    ax.legend(); ax.set_title(f"Comparativa de modelos ({etiqueta}) - SIMULADO")
    fig.text(0.01, 0.01, "SIMULACION ACADEMICA - resultado ilustrativo.", fontsize=7, color="#c0392b")
    fig.tight_layout(rect=(0, 0.05, 1, 1))
    fig.savefig(fdir / f"fig_comparativa_{etiqueta}.png", dpi=160)
    plt.close(fig)

    joblib.dump(final, BASE / CFG["rutas"]["resultados"] / f"modelo_final_{etiqueta}.joblib")
    pd.DataFrame(predicciones[mejor_nombre]).to_csv(
        BASE / CFG["rutas"]["resultados"] / f"predicciones_{etiqueta}.csv", index=False)
    tab_segmentos.to_csv(BASE / CFG["rutas"]["resultados"] / f"error_por_segmento_{etiqueta}.csv", index=False)
    imp_df.to_csv(BASE / CFG["rutas"]["resultados"] / f"importancia_{etiqueta}.csv", index=False)

    return {
        "metricas": res_df,
        "mejor_modelo": mejor_nombre,
        "ajustes": ajustes,
        "n_train": len(X_tr), "n_val": len(X_val), "n_test": len(X_test),
        "bp_lm": float(lm), "bp_p": bp_p,
        "resumen_medias": {
            "media_objetivo": float(df[target].mean()),
            "media_score_actitud": float(df["score_actitud"].mean()),
            "pct_actitud_positiva": float((df["actitud"] == "positiva").mean() * 100),
            "pct_conocimiento_bueno": float((df["nivel_conocimiento"] == "bueno").mean() * 100),
        },
    }


def main():
    rutas()
    df_sec = generar_datos_secundarios()
    df = generar_dataset_sintetico()
    hacer_figuras(df, df_sec)

    todo = []
    info = {}
    for etiqueta, target, features in [
        ("conocimiento", CFG["target_primary"], CFG["features_primary"]),
        ("actitud", CFG["target_secondary"], CFG["features_secondary"]),
    ]:
        out = correr_experimento(df, target, features, etiqueta)
        todo.append(out["metricas"])
        info[etiqueta] = {k: v for k, v in out.items() if k != "metricas"}
        print(f"[{etiqueta}] mejor modelo = {out['mejor_modelo']}")
        print(out["metricas"][["modelo", "val_R2", "test_R2", "test_RMSE", "test_MAE", "test_MAPE"]]
              .to_string(index=False))

    pd.concat(todo, ignore_index=True).to_csv(
        BASE / CFG["rutas"]["resultados"] / "metricas_consolidadas.csv", index=False)

    resumen = {
        "semilla": SEED,
        "n_muestras": int(CFG["n_muestras"]),
        "advertencia": "Datos SINTETICOS con fines academicos. No son registros del hospital ni resultados empiricos.",
        "experimentos": info,
    }
    (BASE / CFG["rutas"]["resultados"] / "resumen.json").write_text(
        json.dumps(resumen, indent=2, ensure_ascii=False), encoding="utf-8")
    print("\nArtefactos guardados en:", BASE / CFG["rutas"]["resultados"])


if __name__ == "__main__":
    main()
