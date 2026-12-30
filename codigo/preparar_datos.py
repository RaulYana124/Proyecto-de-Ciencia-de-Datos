# -*- coding: utf-8 -*-
"""
Preparación reproducible de datos - Proyecto Integrador ICD (UNA Puno).

Fuente oficial (datos abiertos MINSA/CDC, Plataforma Nacional de Datos Abiertos):
  Página: https://www.datosabiertos.gob.pe/dataset/vigilancia-epidemiologica-de-infecciones-respiratorias-agudas-ira
  CSV crudo (141.6 MB, 2,340,865 registros; NO se sube a GitHub por superar 100 MB):
  https://www.datosabiertos.gob.pe/sites/default/files/datos_abiertos_vigilancia_iras_2000_2025.csv

Genera dos artefactos que SÍ están incluidos en el repositorio:
  1) datos/dataset_ira_minsa_real.csv
     Agregado por (ano, semana, departamento) con variables derivadas (33,937 filas).
  2) datos/dataset_ira_minsa_modelado.csv
     Muestra estratificada por departamento (n = 6,000, semilla 20261221), entrada directa de pipeline.py.

Uso típico:
  # Regenerar solo la muestra de modelado desde el agregado ya incluido (sin descargar 141 MB):
  py codigo/preparar_datos.py --desde-agregado

  # Descargar el CSV oficial crudo (si no existe), construir agregado y muestra:
  py codigo/preparar_datos.py --descargar

  # Si ya descargaste el CSV crudo en otra ruta:
  py codigo/preparar_datos.py --crudo "C:/ruta/datos_abiertos_vigilancia_iras_2000_2025.csv"
"""
from __future__ import annotations

import argparse
import hashlib
import json
import urllib.request
from pathlib import Path

import pandas as pd
import yaml

BASE = Path(__file__).resolve().parents[1]
CFG = yaml.safe_load((BASE / "codigo" / "config.yaml").read_text(encoding="utf-8"))
SEED = int(CFG["semilla"])
N_MUESTRA = int(CFG.get("muestra_n", 6000))

KEYS = ["ano", "semana", "departamento"]
SUMCOLS = [
    "ira_no_neumonia",
    "neumonias_men5",
    "neumonias_60mas",
    "hospitalizados_men5",
    "hospitalizados_60mas",
    "defunciones_men5",
    "defunciones_60mas",
]
USECOLS = KEYS + SUMCOLS


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for bloque in iter(lambda: f.read(1024 * 1024), b""):
            h.update(bloque)
    return h.hexdigest()


def descargar_crudo(destino: Path, url: str, forzar: bool = False) -> Path:
    destino.parent.mkdir(parents=True, exist_ok=True)
    if destino.exists() and destino.stat().st_size > 100_000_000 and not forzar:
        print(f"CSV crudo ya existe ({destino.stat().st_size:,} bytes): {destino}")
        return destino

    tmp = destino.with_suffix(destino.suffix + ".part")
    print(f"Descargando fuente oficial desde:\n  {url}\n  -> {destino}")
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=120) as resp, tmp.open("wb") as out:
        esperado = resp.headers.get("Content-Length")
        esperado = int(esperado) if esperado and esperado.isdigit() else None
        descargado = 0
        while True:
            bloque = resp.read(1024 * 1024)
            if not bloque:
                break
            out.write(bloque)
            descargado += len(bloque)
            if descargado % (20 * 1024 * 1024) < 1024 * 1024:
                print(f"  {descargado / (1024 * 1024):.1f} MB descargados...", flush=True)
    if esperado and descargado != esperado:
        raise RuntimeError(f"Descarga incompleta: {descargado} de {esperado} bytes.")
    tmp.replace(destino)
    print(f"Descarga completa: {descargado:,} bytes (SHA256={sha256(destino)})")
    return destino


def construir_agregado(ruta_crudo: Path) -> tuple[pd.DataFrame, int]:
    partes = []
    total_crudo = 0
    for i, ch in enumerate(
        pd.read_csv(ruta_crudo, sep=";", encoding="utf-8-sig", usecols=USECOLS, chunksize=300_000)
    ):
        total_crudo += len(ch)
        g = ch.groupby(KEYS, as_index=False)[SUMCOLS].sum()
        partes.append(g)
        print(f"  chunk {i + 1}: {len(ch):,} filas leídas", flush=True)

    df = pd.concat(partes, ignore_index=True)
    df = df.groupby(KEYS, as_index=False)[SUMCOLS].sum()
    df = df[(df["semana"] >= 1) & (df["semana"] <= 53)]
    df = df[df["ano"].between(2000, 2025)].copy()
    df["departamento"] = df["departamento"].astype(str).str.strip().str.upper()

    # Variables derivadas (calendario aproximado a partir de la semana epidemiológica)
    df["mes_aprox"] = ((df["semana"] - 1) // 4 + 1).clip(1, 12)
    df["trimestre"] = (df["mes_aprox"] - 1) // 3 + 1
    df["es_invierno_andino"] = df["mes_aprox"].isin([5, 6, 7, 8]).astype(int)
    df["tasa_hosp_men5"] = (df["hospitalizados_men5"] / (df["neumonias_men5"] + 1)).round(6)
    df["tasa_def_men5"] = (df["defunciones_men5"] / (df["neumonias_men5"] + 1)).round(6)

    df = df.sort_values(["departamento", "ano", "semana"]).reset_index(drop=True)
    return df, total_crudo


def construir_muestra(df: pd.DataFrame, n: int = N_MUESTRA, semilla: int = SEED) -> pd.DataFrame:
    partes = []
    for _, g in df.groupby("departamento"):
        k = max(1, int(round(len(g) * n / len(df))))
        partes.append(g.sample(n=min(k, len(g)), random_state=semilla))
    s = pd.concat(partes)
    if len(s) > n:
        s = s.sample(n=n, random_state=semilla)
    elif len(s) < n:
        rest = df.loc[~df.index.isin(s.index)]
        s = pd.concat([s, rest.sample(n=n - len(s), random_state=semilla)])
    s = s.sort_values(["departamento", "ano", "semana"]).reset_index(drop=True)
    return s


def main() -> None:
    ap = argparse.ArgumentParser(description="Preparación de datos MINSA/CDC IRA 2000-2025.")
    ap.add_argument("--descargar", action="store_true", help="Descargar el CSV crudo oficial si no existe.")
    ap.add_argument("--forzar", action="store_true", help="Volver a descargar el CSV crudo aunque ya exista.")
    ap.add_argument("--crudo", type=Path, default=None, help="Ruta a un CSV crudo ya descargado.")
    ap.add_argument(
        "--desde-agregado",
        action="store_true",
        help="No leer CSV crudo; regenerar la muestra desde dataset_ira_minsa_real.csv existente.",
    )
    ap.add_argument(
        "--salida-dir",
        type=Path,
        default=BASE / "datos",
        help="Carpeta de salida para los CSV generados (por defecto: datos/).",
    )
    args = ap.parse_args()

    out_dir = args.salida_dir.resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    ruta_real = out_dir / "dataset_ira_minsa_real.csv"
    ruta_modelado = out_dir / "dataset_ira_minsa_modelado.csv"
    url_crudo = CFG.get(
        "url_crudo",
        "https://www.datosabiertos.gob.pe/sites/default/files/datos_abiertos_vigilancia_iras_2000_2025.csv",
    )

    total_crudo = None
    sha_crudo = None
    ruta_crudo_def = BASE / CFG["rutas"]["datos_crudos"]
    usar_crudo = (not args.desde_agregado) and (args.descargar or args.crudo is not None or ruta_crudo_def.exists())
    if usar_crudo:
        ruta_crudo = args.crudo.resolve() if args.crudo else ruta_crudo_def
        if args.descargar or not ruta_crudo.exists():
            if args.crudo and not args.descargar:
                raise FileNotFoundError(f"No existe el archivo --crudo indicado: {ruta_crudo}")
            ruta_crudo = descargar_crudo(ruta_crudo, url_crudo, forzar=args.forzar)
        print(f"Leyendo CSV crudo: {ruta_crudo}")
        sha_crudo = sha256(ruta_crudo)
        sha_esperado = str(CFG.get("sha256_crudo", "")).lower()
        if sha_esperado and sha_crudo.lower() != sha_esperado:
            raise RuntimeError(
                f"SHA256 del CSV crudo no coincide con el oficial verificado.\n"
                f"  Esperado: {sha_esperado}\n  Obtenido: {sha_crudo}"
            )
        df_real, total_crudo = construir_agregado(ruta_crudo)
        df_real.to_csv(ruta_real, index=False, encoding="utf-8")
        print(f"Agregado guardado: {ruta_real} ({df_real.shape[0]:,} filas x {df_real.shape[1]} cols)")
    else:
        if not ruta_real.exists():
            raise FileNotFoundError(
                f"No existe {ruta_real} ni CSV crudo local. Ejecuta con --descargar para obtener el crudo oficial."
            )
        print("Modo sin crudo local: regenerando muestra desde el agregado incluido en datos/.")
        df_real = pd.read_csv(ruta_real, encoding="utf-8", float_precision="round_trip")
        print(f"Usando agregado existente: {ruta_real} ({df_real.shape[0]:,} filas)")

    df_s = construir_muestra(df_real)
    df_s.to_csv(ruta_modelado, index=False, encoding="utf-8")
    print(f"Muestra guardada: {ruta_modelado} ({df_s.shape[0]:,} filas)")

    resumen = {
        "semilla": SEED,
        "url_crudo": url_crudo,
        "pagina_fuente": CFG.get("pagina_fuente"),
        "sha256_crudo_oficial": sha_crudo if sha_crudo else CFG.get("sha256_crudo"),
        "filas_crudas_leidas": int(total_crudo) if total_crudo is not None else None,
        "filas_agregadas": int(len(df_real)),
        "filas_modelado": int(len(df_s)),
        "departamentos": int(df_s["departamento"].nunique()),
        "anos": [int(df_s["ano"].min()), int(df_s["ano"].max())],
        "nulos_agregado": int(df_real.isnull().sum().sum()),
        "nulos_modelado": int(df_s.isnull().sum().sum()),
        "sha256_dataset_ira_minsa_real_csv": sha256(ruta_real),
        "sha256_dataset_ira_minsa_modelado_csv": sha256(ruta_modelado),
    }
    traz_prev_path = out_dir / "trazabilidad_datos.json"
    if resumen["filas_crudas_leidas"] is None and traz_prev_path.exists():
        try:
            prev = json.loads(traz_prev_path.read_text(encoding="utf-8"))
            resumen["filas_crudas_leidas"] = prev.get("filas_crudas_leidas")
        except Exception:
            pass
    traz_prev_path.write_text(
        json.dumps(resumen, indent=2, ensure_ascii=False), encoding="utf-8"
    )
    print(json.dumps(resumen, indent=2, ensure_ascii=False))


if __name__ == "__main__":
    main()
