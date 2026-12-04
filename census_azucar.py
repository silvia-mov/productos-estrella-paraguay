"""Actualiza los datos del azúcar que EE. UU. importa del Paraguay, con la API oficial del U.S. Census Bureau.

Uso (en la PC donde está guardada la clave):
    python census_azucar.py              baja lo último publicado y actualiza los cuadros
    python census_azucar.py --sin-bajar  solo recalcula con lo que ya está en census_crudo/

La clave de la API se lee de la variable de entorno CENSUS_KEY. Nunca se escribe en ningún archivo:
en el registro de consultas (census_crudo/fuentes_census.txt) aparece como [CLAVE].

Qué actualiza (CSV y Excel en datos/, y una hoja de datos/azucar_todos_los_datos.xlsx):
  - azucar_eeuu_mensual: toneladas por mes dentro y fuera de cuota (enero de 2025 en adelante).
  - azucar_arancel_efectivo: valor, toneladas y arancel calculado por año (2020 en adelante).
  - hoja G4_EEUU_por_via_Census: valor por vía de entrada y por año.
Después hay que correr `python azucar.py` para rehacer los gráficos.

Criterio (igual al de la versión del 02/12/2026):
  - País: Paraguay, código 3530. Solo filas con RP = "-", que son el total de cada código
    (las demás filas RP desagregan ese total y no se suman).
  - Dentro de cuota: códigos 1701.xx.10.xx; fuera de cuota: 1701.xx.50.xx (dígitos 7 y 8 del código HTS).
"""
import datetime as dt
import glob
import json
import os
import sys
import time
from pathlib import Path

import pandas as pd
import requests
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

AQUI = Path(__file__).resolve().parent
DATOS = AQUI / "datos"
CRUDO = AQUI / "census_crudo"          # respuestas originales, sin tocar (no se suben al repositorio)
API = "https://api.census.gov/data/timeseries/intltrade/imports/hs"
PARAGUAY = "3530"
MESES = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]
VARS = "I_COMMODITY,I_COMMODITY_SDESC,CTY_CODE,CTY_NAME,RP,CON_VAL_{s},CON_QY1_{s},UNIT_QY1,CAL_DUT_{s},DUT_VAL_{s}"
PRIMER_ANIO, PRIMER_MES = 2020, "2025-01"


# ---------------------------------------------------------------- descarga
def consultar(params, clave):
    """Una consulta a la API. Devuelve (código HTTP, texto). Reintenta si falla la conexión."""
    for intento in range(4):
        try:
            r = requests.get(API, params={**params, "key": clave}, timeout=120, allow_redirects=False)
            return r.status_code, r.text
        except requests.RequestException:
            time.sleep(2 ** intento)
    raise SystemExit("No se pudo conectar con api.census.gov después de 4 intentos.")


def registrar(estado, params, destino=""):
    url = API + "?" + "&".join(f"{k}={v}" for k, v in params.items()) + "&key=[CLAVE]"
    hora = dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    with open(CRUDO / "fuentes_census.txt", "a", encoding="utf-8") as f:
        f.write(f"{hora} HTTP {estado} {url}" + (f" -> {destino}" if destino else "") + "\n")


def ultimo_mes(clave):
    """Último mes publicado: se prueba hacia atrás desde el mes actual (204 = todavía sin datos)."""
    d = dt.date.today().replace(day=1)
    for _ in range(6):
        p = {"get": "CON_VAL_MO", "COMM_LVL": "HS2", "I_COMMODITY": "17", "CTY_CODE": PARAGUAY, "time": d.strftime("%Y-%m")}
        estado, _texto = consultar(p, clave)
        registrar(estado, p)
        if estado == 200:
            return d.year, d.month
        if estado in (301, 302, 401, 403):
            raise SystemExit("El Census rechazó la clave (revisá que CENSUS_KEY esté bien escrita y activada).")
        d = (d - dt.timedelta(days=1)).replace(day=1)
    raise SystemExit("No se encontró ningún mes publicado en los últimos 6 meses.")


def bajar(clave):
    CRUDO.mkdir(exist_ok=True)
    anio, mes = ultimo_mes(clave)
    print(f"Último mes publicado por el Census: {MESES[mes - 1]}-{anio}")
    pedidos = [(f"{a}-12", "YR", f"anual_ytd_{a}-12") for a in range(PRIMER_ANIO, anio)]
    pedidos.append((f"{anio}-{mes:02d}", "YR", f"anual_ytd_{anio}-{mes:02d}"))
    d = dt.date.fromisoformat(PRIMER_MES + "-01")
    while (d.year, d.month) <= (anio, mes):
        pedidos.append((d.strftime("%Y-%m"), "MO", f"mensual_{d:%Y-%m}"))
        d = (d + dt.timedelta(days=32)).replace(day=1)
    # los años completos ya bajados no cambian: no se vuelven a pedir
    for t, s, nombre in pedidos:
        archivo = CRUDO / f"{nombre}_hs10_1701_todos_paises.json"
        if archivo.exists() and s == "YR" and t.endswith("-12") and int(t[:4]) < anio:
            continue
        p = {"get": VARS.format(s=s), "COMM_LVL": "HS10", "I_COMMODITY": "1701*", "time": t}
        estado, texto = consultar(p, clave)
        if estado != 200:
            registrar(estado, p)
            raise SystemExit(f"La consulta de {t} devolvió HTTP {estado}.")
        archivo.write_text(texto, encoding="utf-8")
        registrar(estado, p, f"census_crudo/{archivo.name}")
        print("  bajado", archivo.name)
    # se borra el parcial viejo del año en curso (por ejemplo, ene-sep cuando ya salió ene-oct)
    for f in CRUDO.glob(f"anual_ytd_{anio}-*_hs10_1701_todos_paises.json"):
        if f.name != f"anual_ytd_{anio}-{mes:02d}_hs10_1701_todos_paises.json":
            f.unlink()


# ---------------------------------------------------------------- cálculo
def filas_paraguay(archivo):
    d = json.loads(Path(archivo).read_text(encoding="utf-8"))
    h = d[0]
    return [dict(zip(h, z)) for z in d[1:] if dict(zip(h, z))["CTY_CODE"] == PARAGUAY and dict(zip(h, z))["RP"] == "-"]


def num(fila, clave):
    return float(fila.get(clave) or 0)


def suma(filas, var, condicion=lambda c: True):
    return sum(num(z, var) for z in filas if condicion(z["I_COMMODITY"]))


def dentro(c):
    return c[6:8] == "10"


def fuera(c):
    return c[6:8] == "50"


def calcular(carpeta=CRUDO):
    anuales = sorted(glob.glob(str(Path(carpeta) / "anual_ytd_*_hs10_1701_todos_paises.json")))
    mensuales = sorted(glob.glob(str(Path(carpeta) / "mensual_*_hs10_1701_todos_paises.json")))
    if not anuales or not mensuales:
        raise SystemExit(f"No hay respuestas del Census en {carpeta}. Corré primero sin --sin-bajar.")

    via, efectivo = [], []
    for f in anuales:
        t = Path(f).name[10:17]                                   # AAAA-MM
        anio, mes = int(t[:4]), int(t[5:])
        p = filas_paraguay(f)
        total = suma(p, "CON_VAL_YR")
        etiqueta = str(anio) if mes == 12 else (f"{anio} (ene)" if mes == 1 else f"{anio} (ene-{MESES[mes - 1]})")
        via.append({"Año": etiqueta,
                    "Orgánico dentro de cuota: azúcar especial 1701.99.10.15": suma(p, "CON_VAL_YR", lambda c: c == "1701991015") / 1e6,
                    "Orgánico dentro de cuota: crudo con CQE 1701.14.10.20": suma(p, "CON_VAL_YR", lambda c: c == "1701141020") / 1e6,
                    "Orgánico fuera de cuota 1701.99.50.15": suma(p, "CON_VAL_YR", lambda c: c == "1701995015") / 1e6,
                    "Convencional y otros": suma(p, "CON_VAL_YR", lambda c: c not in ("1701991015", "1701141020", "1701995015")) / 1e6,
                    "Total (mill. USD)": total / 1e6,
                    "Toneladas": suma(p, "CON_QY1_YR") / 1e3,
                    "Arancel calculado (mill. USD)": suma(p, "CAL_DUT_YR") / 1e6,
                    "% fuera de cuota": 100 * suma(p, "CON_VAL_YR", fuera) / max(total, 1)})
        efectivo.append({"Año": str(anio) if mes == 12 else f"{anio}*",
                         "Valor importado (mill. USD)": round(total / 1e6, 2),
                         "Toneladas": round(suma(p, "CON_QY1_YR") / 1e3),
                         "Arancel calculado (mill. USD)": round(suma(p, "CAL_DUT_YR") / 1e6, 2),
                         "Arancel / valor (%)": round(100 * suma(p, "CAL_DUT_YR") / max(total, 1), 1)})

    mensual = []
    for f in mensuales:
        t = Path(f).name[8:15]
        p = filas_paraguay(f)
        mensual.append({"Mes": f"{MESES[int(t[5:]) - 1]}-{t[2:4]}",
                        "Dentro de cuota (t)": round(suma(p, "CON_QY1_MO", dentro) / 1e3),
                        "Fuera de cuota (t)": round(suma(p, "CON_QY1_MO", fuera) / 1e3)})
    return pd.DataFrame(via).round(2), pd.DataFrame(efectivo), pd.DataFrame(mensual)


# ---------------------------------------------------------------- guardado
def formato(ruta, hoja=None):
    wb = load_workbook(ruta)
    ws = wb[hoja] if hoja else wb.active
    for c in ws[1]:
        c.font = Font(bold=True, color="3A3536")
        c.fill = PatternFill("solid", fgColor="DCE6E7")
    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = min(60, max(10, max(len(str(c.value or "")) for c in col) + 2))
    wb.save(ruta)


def guardar(df, nombre):
    df.to_csv(DATOS / f"{nombre}.csv", index=False, encoding="utf-8-sig")
    df.to_excel(DATOS / f"{nombre}.xlsx", index=False)
    formato(DATOS / f"{nombre}.xlsx")


def main():
    if "--sin-bajar" not in sys.argv:
        clave = os.environ.get("CENSUS_KEY", "").strip()
        if not clave:
            raise SystemExit("Falta la variable de entorno CENSUS_KEY con la clave de la API del Census.")
        bajar(clave)
    via, efectivo, mensual = calcular()
    guardar(mensual, "azucar_eeuu_mensual")
    guardar(efectivo, "azucar_arancel_efectivo")
    todos = DATOS / "azucar_todos_los_datos.xlsx"
    with pd.ExcelWriter(todos, mode="a", engine="openpyxl", if_sheet_exists="replace") as w:
        via.to_excel(w, sheet_name="G4_EEUU_por_via_Census", index=False)
    formato(todos, "G4_EEUU_por_via_Census")
    print(f"Listo: {len(mensual)} meses (hasta {mensual['Mes'].iloc[-1]}) y {len(via)} años. "
          "Ahora corré `python azucar.py` para rehacer los gráficos.")


if __name__ == "__main__":
    main()
