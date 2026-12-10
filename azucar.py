"""Página «Productos estrella», sección del azúcar: datos para descargar (CSV y Excel) y gráficos de Datawrapper.

Uso (desde la raíz del repositorio, con acceso a api.datawrapper.de y la clave de la API configurada en el entorno):
    python azucar.py

Lee datos/azucar_todos_los_datos.xlsx (todas las series, con sus fuentes), escribe un CSV y un Excel por cuadro
en datos/ y crea o actualiza los gráficos (sus números quedan en datawrapper_ids.json).
"""
import json
import re
import os
from pathlib import Path

import pandas as pd
import requests
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

AQUI = Path(__file__).resolve().parent
DATOS = AQUI / "datos"
IDS = AQUI / "datawrapper_ids.json"
API = "https://api.datawrapper.de/v3"
H = {"Authorization": "Bearer " + os.environ.get("DATAWRAPPER_TOKEN", "proxy-injected")}
VERDE, AZUL, ROSA, GRIS, MENTA = "#3c6e71", "#284b63", "#d8a7b1", "#8c8486", "#8fb8ba"
PUBLICAR = {"blocks": {"logo": {"enabled": False}, "embed": False, "download-pdf": False, "download-svg": False,
                       "get-the-data": True, "download-image": True}, "autoDarkMode": True}
X = pd.read_excel(DATOS / "azucar_todos_los_datos.xlsx", sheet_name=None)


def guardar(df, nombre):
    """Cada cuadro en CSV y en Excel (encabezado en verde azulado claro, columnas a medida)."""
    df.to_csv(DATOS / f"{nombre}.csv", index=False, encoding="utf-8-sig")
    ruta = DATOS / f"{nombre}.xlsx"
    df.to_excel(ruta, index=False)
    wb = load_workbook(ruta); ws = wb.active
    for c in ws[1]:
        c.font = Font(bold=True, color="3A3536"); c.fill = PatternFill("solid", fgColor="DCE6E7")
    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = min(60, max(10, max(len(str(c.value or "")) for c in col) + 2))
    wb.save(ruta)


def grafico(clave, tipo, titulo, df, describe, visualize, notas="", datos=None):
    ids = json.loads(IDS.read_text()) if IDS.exists() else {}
    if clave not in ids:
        r = requests.post(f"{API}/charts", headers=H, json={"title": titulo, "type": tipo}, timeout=60)
        r.raise_for_status()
        ids[clave] = r.json()["id"]
        IDS.write_text(json.dumps(ids, indent=1, ensure_ascii=False))
    cid = ids[clave]
    requests.put(f"{API}/charts/{cid}/data", headers={**H, "Content-Type": "text/csv"},
                 data=df.to_csv(index=False).encode("utf-8"), timeout=60).raise_for_status()
    meta = {"describe": {"byline": "", **describe}, "annotate": {"notes": notas},
            "visualize": {"dark-mode-invert": True, "show-tooltips": True} | visualize, "publish": PUBLICAR}
    if datos:
        meta["data"] = datos
    requests.patch(f"{API}/charts/{cid}", headers=H, timeout=60,
                   json={"title": titulo, "type": tipo, "language": "es-AR", "metadata": meta}).raise_for_status()
    requests.post(f"{API}/charts/{cid}/publish", headers=H, timeout=120).raise_for_status()
    print(clave, f"https://datawrapper.dwcdn.net/{cid}/")
    return cid


NOMBRES_MES = {"ene": "enero", "feb": "febrero", "mar": "marzo", "abr": "abril", "may": "mayo", "jun": "junio", "jul": "julio",
               "ago": "agosto", "sep": "septiembre", "oct": "octubre", "nov": "noviembre", "dic": "diciembre"}


def parcial(etiquetas):
    """Nota del año incompleto del Census, por ejemplo "* 2026: enero a octubre." (vacía si todos los años están completos)."""
    m = re.match(r"(\d{4}) \(ene(?:-(\w+))?\)", str(list(etiquetas)[-1]))
    if not m:
        return ""
    return f"* {m.group(1)}: " + ("enero." if not m.group(2) else f"enero a {NOMBRES_MES[m.group(2)]}.")


def fuente(nombre, url):
    return {"source-name": nombre, "source-url": url}


def produccion():
    g = X["G1_produccion_MIC"].copy()
    # 2023: solo hay total; la UIP y el Centro Azucarero estiman 52% orgánica
    g.loc[g["Año"] == 2023, "Azúcar orgánica (t)"] = round(g.loc[g["Año"] == 2023, "Total (t)"] * 0.52)
    g.loc[g["Año"] == 2023, "Azúcar blanca (t)"] = g["Total (t)"] - g["Azúcar orgánica (t)"]
    w = pd.DataFrame({"Año": g["Año"].map(lambda a: "2023*" if a == 2023 else str(a)),
                      "Orgánica": (g["Azúcar orgánica (t)"] / 1000).round(1),
                      "Convencional (blanca)": (g["Azúcar blanca (t)"] / 1000).round(1)})
    for c in ["Azúcar blanca (t)", "Azúcar orgánica (t)", "Total (t)"]:
        g[c] = g[c].round().astype("Int64")
    guardar(g, "azucar_produccion")
    return grafico("produccion", "stacked-column-chart",
                   "Al menos la mitad del azúcar que produce el Paraguay es orgánico", w,
                   {"intro": "Producción de azúcar por tipo, miles de toneladas.", "number-format": "0,0.0", "number-append": " mil t",
                    **fuente("MIC (solicitudes de acceso a la información pública 57844 y 65699); UIP y Centro Azucarero (2023)",
                             "https://informacionpublica.paraguay.gov.py")},
                   {"custom-colors": {"Orgánica": VERDE, "Convencional (blanca)": ROSA}, "show-color-key": True,
                    "grid-lines": "show", "y-grid-format": "0,0", "tooltip-number-format": "0,0.0"},
                   "No hay datos de 2022. * 2023: total de la UIP y el Centro Azucarero, que estiman 52% orgánica.", {"transpose": True, "column-format": {"Año": {"type": "text"}}})


def exportaciones():
    g = X["G2_export_BCP"].copy()
    w = pd.DataFrame({"Año": g["Año"].astype(str).str.replace(" (ene-sep)", "*", regex=False),
                      "Estados Unidos": g["EEUU (mill. USD FOB)"], "Resto del mundo": g["Resto del mundo (mill. USD FOB)"]})
    guardar(g, "azucar_exportaciones")
    return grafico("exportaciones", "stacked-column-chart",
                   "Estados Unidos explica la caída del azúcar exportado y también la recuperación de 2026", w,
                   {"intro": "Exportaciones de azúcar del Paraguay (NCM 1701) por destino, millones de USD FOB.", "number-format": "0,0.0",
                    "number-prepend": "USD ", "number-append": " mill.", **fuente("BCP (SICEX)", "https://www.bcp.gov.py")},
                   {"custom-colors": {"Estados Unidos": AZUL, "Resto del mundo": ROSA}, "show-color-key": True,
                    "grid-lines": "show", "y-grid-format": "0", "tooltip-number-format": "0,0.0"},
                   "* 2026: enero a septiembre.", {"transpose": True, "column-format": {"Año": {"type": "text"}}})


def arancel_por_via():
    g = X["G3_arancel_por_via"].copy()
    nombres = ["Cuota propia, crudo con certificado (CQE)", "Cuota de azúcar especial (orgánico)", "Fuera de cuota, crudo",
               "Fuera de cuota, refinado u orgánico", "Fuera de cuota, crudo: propuesta de USTR", "Fuera de cuota, refinado u orgánico: propuesta de USTR"]
    w = pd.DataFrame({"Vía de entrada": nombres, "USD por tonelada": g["Arancel (USD por t)"].round(0),
                      "% del precio de exportación": g["% del precio FOB (0,71 USD/kg)"]})
    guardar(g, "azucar_arancel_por_via")
    return grafico("arancel_por_via", "d3-bars",
                   "Fuera de cuota, el arancel se lleva la mitad del precio; con la propuesta de EEUU, más que el precio entero", w,
                   {"intro": "Arancel de EEUU por tonelada de azúcar paraguayo según la vía de entrada. El precio de exportación "
                             "promedio fue de unos USD 710 por tonelada.", "number-format": "0,0", "number-prepend": "USD ",
                    **fuente("USITC (HTS 2026, caps. 17 y 99); USTR (Federal Register 2026-24231)", "https://hts.usitc.gov")},
                   {"base-color": VERDE, "custom-colors": {nombres[4]: ROSA, nombres[5]: ROSA},
                    "show-values": True, "value-label-format": "0,0", "sort-bars": False},
                   "En rosa, la propuesta de USTR del 25/11/2026, que todavía no rige. Pasá el mouse por cada barra para ver "
                   "qué parte del precio de exportación representa el arancel.")


def eeuu_por_via():
    g = X["G4_EEUU_por_via_Census"].copy()
    g["Año"] = g["Año"].astype(str)
    nota = parcial(g["Año"])
    fu = g["% fuera de cuota"]
    w = pd.DataFrame({"Año": g["Año"].str.replace(r" \(ene(-\w+)?\)", "*", regex=True),
                      "Orgánico, cuota de azúcar especial": g.iloc[:, 1], "Orgánico crudo, cuota propia con CQE": g.iloc[:, 2],
                      "Orgánico fuera de cuota": g.iloc[:, 3], "Convencional y otros": g.iloc[:, 4]})
    guardar(g, "azucar_eeuu_por_via")
    return grafico("eeuu_por_via", "stacked-column-chart",
                   "En 2026, casi todo el azúcar paraguayo entró a EEUU fuera de cuota", w,
                   {"intro": "Importaciones de EEUU desde el Paraguay por vía de entrada, millones de USD.", "number-format": "0,0.0",
                    "number-prepend": "USD ", "number-append": " mill.",
                    **fuente("U.S. Census Bureau, International Trade API (HTS 10 dígitos)", "https://api.census.gov/data/timeseries/intltrade/imports/hs")},
                   {"custom-colors": {"Orgánico, cuota de azúcar especial": VERDE, "Orgánico crudo, cuota propia con CQE": MENTA,
                                      "Orgánico fuera de cuota": ROSA, "Convencional y otros": GRIS},
                    "show-color-key": True, "grid-lines": "show", "y-grid-format": "0", "tooltip-number-format": "0,0.0"},
                   (nota + " " if nota else "") + f"Fuera de cuota: {fu.iloc[0]:.1f}% del valor en {g['Año'].iloc[0]}, "
                   f"{fu.iloc[-2]:.0f}% en {g['Año'].iloc[-2][:4]} y {fu.iloc[-1]:.0f}% en {g['Año'].iloc[-1][:4]}.".replace(".", ",", 1),
                   {"transpose": True, "column-format": {"Año": {"type": "text"}}})


def participacion():
    g = X["G5_particip_FAOSTAT"].copy()
    w = g[["Año", "Paraguay (%)", "Brasil (%)", "Colombia (%)", "Argentina (%)"]].copy()
    w.columns = ["Año", "Paraguay", "Brasil", "Colombia", "Argentina"]
    w["Año"] = w["Año"].astype(str)
    guardar(g, "azucar_participacion_eeuu")
    return grafico("participacion", "d3-lines",
                   "El Paraguay perdió peso en el azúcar refinado que compra EEUU", w,
                   {"intro": "Participación de cada país en el valor del azúcar refinado que importa EEUU (%).", "number-format": "0.0",
                    "number-append": "%", **fuente("FAOSTAT, matriz detallada del comercio", "https://www.fao.org/faostat/es/#data")},
                   {"custom-colors": {"Paraguay": VERDE, "Brasil": AZUL, "Colombia": ROSA, "Argentina": GRIS},
                    "lines": {"Paraguay": {"width": "style2", "symbols": {"enabled": True, "on": "every", "style": "fill"}}},
                    "labeling": "right", "label-colors": True, "label-margin": 90, "y-grid-format": "0", "tooltip-number-format": "0.0",
                    "x-tick-format": "YYYY", "tooltip-x-format": "YYYY", "interpolation": "linear"},
                   "Otros proveedores grandes en 2024: México (20,7%) y Guatemala (12,9%).")


def margen():
    g = X["G6_margen_relativo"].copy()
    esc = ["2024, sin recargos", "Aranceles IEEPA (nov-2025)", "Sección 122 (feb–jul 2026)", "Desde el 24/07/2026", "Propuesta de USTR (no vigente)"]
    w = pd.DataFrame({"Escenario": esc, "USD por tonelada": g["Margen relativo (USD/t)"].round(0),
                      "% del precio": g["Margen relativo (% del precio PY)"]})
    guardar(g, "azucar_margen_relativo")
    ap = X["T_margen_aranceles_pais"].copy()
    guardar(ap, "azucar_arancel_por_pais")
    return grafico("margen", "column-chart",
                   "Desde julio de 2026, el Paraguay paga USD 147 menos por tonelada que sus competidores", w[["Escenario", "USD por tonelada"]],
                   {"intro": "Margen de preferencia relativo del Paraguay en el azúcar orgánico fuera de cuota (HTS 1701.99.50.15): "
                             "arancel promedio de los competidores menos el del Paraguay, en USD por tonelada. Arriba de 0, el "
                             "Paraguay paga menos.", "number-format": "0,0", "number-prepend": "USD ",
                    **fuente("Cálculo propio con U.S. Census Bureau, USITC y USTR; método de Fugazza y Nicita (2011) y Porto (2023)",
                             "https://github.com/silvia-mov/productos-estrella-paraguay")},
                   {"base-color": VERDE, "negativeColor": {"enabled": True, "value": ROSA}, "valueLabels": {"show": "always", "format": "0,0"},
                    "show-values": True, "value-label-format": "0,0", "grid-lines": "show", "y-grid-format": "0"},
                   "Competidores ponderados por lo que le vendieron a EEUU en 2025–2026: Brasil 47%, Argentina 36%, Colombia 12%, "
                   "otros 5%. La propuesta de USTR todavía no rige.")


def leer(nombre):
    return pd.read_csv(DATOS / f"{nombre}.csv", encoding="utf-8-sig", dtype={"Año": str, "Código": str})


def arancel_efectivo():
    g = leer("azucar_arancel_efectivo")
    ult = g["Arancel / valor (%)"].iloc[-1]
    via = X["G4_EEUU_por_via_Census"]["Año"].astype(str)
    w = g[["Año", "Arancel / valor (%)"]].rename(columns={"Arancel / valor (%)": "Arancel pagado (% del valor)"})
    return grafico("arancel_efectivo", "column-chart",
                   f"El arancel que pagó el azúcar paraguayo en EEUU pasó del 2% al {ult:.0f}% de su valor", w,
                   {"intro": "Arancel calculado sobre el valor del azúcar que EEUU compró al Paraguay (HTS 1701), %.", "number-format": "0.0",
                    "number-append": "%", **fuente("U.S. Census Bureau, International Trade API", "https://api.census.gov/data/timeseries/intltrade/imports/hs")},
                   {"base-color": VERDE, "custom-colors": {a: ROSA for a in g["Año"] if a[:4] >= "2025"}, "show-values": True,
                    "valueLabels": {"show": "always", "format": "0.0"}, "value-label-format": "0.0", "grid-lines": "show", "y-grid-format": "0"},
                   (parcial(via) + " " if parcial(via) else "") + "Es una estimación del Census y subestima lo pagado (algunas operaciones fuera de cuota "
                   "figuran sin arancel calculado).", {"column-format": {"Año": {"type": "text"}}})


def mensual():
    g = leer("azucar_eeuu_mensual")
    w = g.rename(columns={"Dentro de cuota (t)": "Dentro de cuota", "Fuera de cuota (t)": "Fuera de cuota"})
    return grafico("mensual", "stacked-column-chart",
                   "Desde septiembre de 2025, la mayor parte del azúcar entra pagando el arancel alto", w,
                   {"intro": "Azúcar que EEUU importó del Paraguay cada mes, según la vía, toneladas.", "number-format": "0,0",
                    "number-append": " t", **fuente("U.S. Census Bureau, International Trade API (HTS 10 dígitos)", "https://api.census.gov/data/timeseries/intltrade/imports/hs")},
                   {"custom-colors": {"Dentro de cuota": VERDE, "Fuera de cuota": ROSA}, "show-color-key": True,
                    "grid-lines": "show", "y-grid-format": "0,0", "tooltip-number-format": "0,0"},
                   "Dentro de cuota: códigos 1701.xx.10 (cuota propia con CQE y cuota de azúcar especial). Fuera de cuota: 1701.xx.50. "
                   "El año fiscal de EEUU empieza el 1 de octubre.", {"transpose": True, "column-format": {"Mes": {"type": "text"}}})


def rendimiento():
    g = leer("azucar_rendimiento_cana")
    return grafico("rendimiento", "d3-lines",
                   "Una hectárea de caña rinde en el Paraguay menos que en Brasil y Colombia", g,
                   {"intro": "Rendimiento de la caña de azúcar, toneladas por hectárea.", "number-format": "0.0", "number-append": " t/ha",
                    **fuente("FAOSTAT, cultivos y productos de ganadería (QCL)", "https://www.fao.org/faostat/es/#data")},
                   {"custom-colors": {"Paraguay": VERDE, "Brasil": AZUL, "Colombia": ROSA, "Argentina": GRIS},
                    "lines": {"Paraguay": {"width": "style2", "symbols": {"enabled": True, "on": "last", "style": "fill"}}},
                    "labeling": "right", "label-colors": True, "label-margin": 90, "y-grid-format": "0", "tooltip-number-format": "0.0",
                    "x-tick-format": "YYYY", "tooltip-x-format": "YYYY", "interpolation": "linear"},
                   "Datos de los institutos nacionales y estimaciones de la FAO.")


def cana():
    """Superficie y producción de caña: Síntesis Estadísticas del MAG (cuadro 08, cada una trae también el año anterior),
    INE (2023/24) y MAG, solicitud AIP 89057 (proyección 2024/25). 2021/22 y 2022/23 no están publicados."""
    filas = [("2008/09", 100000, 4800000, "MAG, Producción Agropecuaria 2009/10"),
             ("2009/10", 100000, 5130941, "MAG, Síntesis Estadística 2010/11"),
             ("2010/11", 104055, 5339010, "MAG, Síntesis Estadística 2010/11"),
             ("2011/12", 115000, 4186000, "MAG, Síntesis Estadística 2011/12"),
             ("2012/13", 116000, 5544797, "MAG, Síntesis Estadística 2012/13"),
             ("2013/14", 118000, 6372000, "MAG, Síntesis Estadística 2014/15"),
             ("2014/15", 120000, 6701433, "MAG, Síntesis Estadística 2014/15"),
             ("2015/16", 120000, 6708000, "MAG, Síntesis Estadística 2015/16"),
             ("2016/17", 118000, 6608000, "MAG, Síntesis Estadística 2016/17"),
             ("2017/18", 110000, 6160000, "MAG, Síntesis Estadística 2017/18"),
             ("2018/19", 103000, 5819500, "MAG, Síntesis Estadística 2018/19"),
             ("2019/20", 105000, 7430975, "MAG, Síntesis Estadística 2019/20"),
             ("2020/21", 105000, 7221100, "MAG, Síntesis Estadística 2020/21"),
             ("2021/22", None, None, "Sin publicar"),
             ("2022/23", None, None, "Sin publicar"),
             ("2023/24", 110000, 6864550, "INE, Compendio Estadístico 2024 (datos del MAG)"),
             ("2024/25*", 110600, 6193600, "MAG, solicitud de acceso a la información pública N.º 89057")]
    g = pd.DataFrame(filas, columns=["Año agrícola", "Superficie (ha)", "Producción (t)", "Fuente"])
    g["Rendimiento (t/ha)"] = (g["Producción (t)"] / g["Superficie (ha)"]).round(1)
    g[["Superficie (ha)", "Producción (t)"]] = g[["Superficie (ha)", "Producción (t)"]].astype("Int64")
    g = g[["Año agrícola", "Superficie (ha)", "Producción (t)", "Rendimiento (t/ha)", "Fuente"]]
    guardar(g, "azucar_cana_superficie_produccion")
    w = pd.DataFrame({"Año agrícola": g["Año agrícola"], "Producción (millones de t)": (g["Producción (t)"] / 1e6).round(2)})
    return grafico("cana", "column-chart",
                   "La producción de caña subió con casi la misma superficie", w,
                   {"intro": "Producción de caña de azúcar por año agrícola, millones de toneladas. Incluye la caña para la industria y la "
                             "forrajera.", "number-format": "0.00",
                    **fuente("MAG, Síntesis Estadísticas (cuadro 08); INE; MAG, solicitud AIP 89057",
                             "https://github.com/silvia-mov/productos-estrella-paraguay")},
                   {"base-color": VERDE, "custom-colors": {"2024/25*": ROSA}, "show-values": True,
                    "valueLabels": {"show": "always", "format": "0.0"}, "value-label-format": "0.0", "grid-lines": "show",
                    "y-grid-format": "0"},
                   "La superficie se mantuvo entre 100.000 y 120.000 ha en todo el período. 2021/22 y 2022/23: sin datos publicados. "
                   "* Proyección del MAG.", {"column-format": {"Año agrícola": {"type": "text"}}})


DPTOS = ["Concepción", "San Pedro", "Cordillera", "Guairá", "Caaguazú", "Caazapá", "Itapúa", "Misiones", "Paraguarí", "Alto Paraná",
         "Central", "Ñeembucú", "Amambay", "Canindeyú", "Presidente Hayes", "Alto Paraguay", "Boquerón"]


def cana_departamentos(carpeta_pdf):
    """Caña por departamento 2009/10-2020/21: cuadro de la caña (08; 06 en 2020/21) de cada Síntesis Estadística del MAG (release SINTESIS_MAG).
    Cada departamento suma el total del país. Ojo: el MAG reparte el total con los mismos porcentajes durante varios años
    (2009/10-2013/14, 2014/15-2018/19, 2019/20-2020/21), así que no es una serie medida año por año. Solo descarga, sin gráfico."""
    import subprocess
    filas = []
    for f in sorted(Path(carpeta_pdf).glob("*.pdf")):
        t = subprocess.run(["pdftotext", "-layout", str(f), "-"], capture_output=True, text=True).stdout.splitlines()
        for i, l in enumerate(t):
            if not re.search(r"CA[ÑN]A\s+DE", l, re.I) or not any("Cuadro" in x for x in t[max(0, i - 3):i + 2]):
                continue
            bloque = t[i:i + 60]
            anio = next((f"{m.group(1)}/{m.group(3)}" for x in bloque for m in [re.search(r"(20\d\d)\s*/\s*(20)?(\d\d)\b", x)] if m), None)
            vistos = {}
            for x in bloque:
                if x.strip().startswith("Fuente"):
                    break
                m = re.match(r"\s*(\d\d)\s*\.\s+\D+?\s+(\d[\d.,]*|-)\s+(\d[\d.,]*|-)", x)
                if m and int(m.group(1)) <= 17 and int(m.group(1)) not in vistos:
                    n = lambda v: 0 if v == "-" else int(re.sub(r"[.,]", "", v))
                    vistos[int(m.group(1))] = (n(m.group(2)), n(m.group(3)))
            if len(vistos) == 17 and anio:
                for k, (ha, t_) in vistos.items():
                    filas.append((anio, DPTOS[k - 1], ha, t_))
                break
    g = pd.DataFrame(filas, columns=["Año agrícola", "Departamento", "Superficie (ha)", "Producción (t)"]).drop_duplicates(["Año agrícola", "Departamento"])
    g["Rendimiento (t/ha)"] = (g["Producción (t)"] / g["Superficie (ha)"].where(g["Superficie (ha)"] > 0)).round(1)
    g["Fuente"] = "MAG, Síntesis Estadística " + g["Año agrícola"] + ", cuadro de la caña de azúcar (estimación de la DCEA)"
    g["Advertencia"] = ("Estimación: el MAG reparte el total del país entre departamentos con porcentajes fijos por períodos "
                        "(2009/10-2013/14, 2014/15-2018/19, 2019/20-2020/21). No comparar años dentro de un mismo período.")
    orden = {d: i for i, d in enumerate(DPTOS)}
    g = g.sort_values(["Año agrícola", "Departamento"], key=lambda c: c.map(orden) if c.name == "Departamento" else c)
    guardar(g, "azucar_cana_por_departamento")
    return g


def mapa():
    import requests as rq
    g = leer("azucar_cana_por_distrito").rename(columns={"Código": "cod", "Hectáreas": "Hectareas"})
    bm = rq.get(f"{API}/basemaps/paraguay-districts", headers=H, timeout=60).json()
    geo = {x["properties"]["ADM2_PCODE"]: (x["properties"]["ADM2_ES"], x["properties"]["ADM1_ES"].title())
           for x in bm["content"]["objects"]["regions"]["geometries"]}
    d = g[g.cod.isin(geo)]
    resto = pd.DataFrame([dict(cod=k, Departamento=v[1], Distrito=v[0], Fincas=0, Hectareas=0, Toneladas=0)
                          for k, v in geo.items() if k not in set(g.cod)])
    d = pd.concat([d, resto])
    viz = {"basemap": "paraguay-districts", "map-key-attr": "ADM2_PCODE", "map-padding": 10, "zoomable": True,
           "colorscale": {"enabled": True, "mode": "discrete", "stops": "custom", "customStops": [0, 1, 100, 500, 2000, 5000, 20000],
                          "colors": [{"color": "#f2ece9", "position": 0}, {"color": "#8fb8ba", "position": 0.3},
                                     {"color": "#3c6e71", "position": 0.6}, {"color": "#284b63", "position": 1}], "interpolation": "equidistant"},
           "legends": {"color": {"enabled": True, "title": "Hectáreas de caña", "labels": "ranges", "orientation": "horizontal", "position": "above"}},
           "tooltip": {"enabled": True, "sticky": True, "title": "{{ Distrito }} ({{ Departamento }})",
                       "body": '{{ FORMAT(Hectareas, "0,0") }} ha de caña para la industria<br>{{ FORMAT(Fincas, "0,0") }} fincas · '
                               '{{ FORMAT(Toneladas, "0,0") }} t de caña'}}
    cid = grafico("mapa_cana", "d3-maps-choropleth", "La caña de azúcar se concentra en Guairá, Caaguazú y Cordillera", d,
                  {"intro": "Superficie de caña de azúcar para uso industrial por distrito, hectáreas, 2022. Pasá el cursor (o tocá) "
                            "un distrito para ver fincas y producción.",
                   **fuente("MAG, VI Censo Agropecuario Nacional 2022, Volumen 3, cuadro 39", "https://geoportal.mag.gov.py")},
                  viz, "Laurel (Canindeyú, 5.710 ha, 3 fincas) y otros distritos creados después del mapa base no aparecen en el "
                       "mapa; sus datos están en la descarga. Total país: 9.658 fincas, 90.333 ha y 5,05 millones de t.",
                  {"column-format": {"cod": {"type": "text"}}})
    rq.patch(f"{API}/charts/{cid}", headers=H, json={"metadata": {"axes": {"keys": "cod", "values": "Hectareas"}}}, timeout=60).raise_for_status()
    rq.post(f"{API}/charts/{cid}/publish", headers=H, timeout=120).raise_for_status()
    return cid


def exportado():
    """Parte de la producción que se exporta: producción del MIC y exportaciones oficiales de FAOSTAT (marca A).
    La producción y el consumo del balance de FAOSTAT no se usan: son estimados y no coinciden con el MIC."""
    p = leer("azucar_produccion")[["Año", "Total (t)", "Fuente"]].rename(columns={"Total (t)": "Producción (t)", "Fuente": "Fuente de la producción"})
    e = leer("azucar_faostat_exportaciones")[["Año", "Total exportado (t)"]]
    g = p.merge(e, on="Año")
    g["Exportado (% de la producción)"] = (100 * g["Total exportado (t)"] / g["Producción (t)"]).round(1)
    g["Fuente de la exportación"] = "FAOSTAT, SCL (dato oficial, marca A)"
    guardar(g, "azucar_exportado_produccion")
    w = pd.DataFrame({"Año": g["Año"], "Exportado": (g["Total exportado (t)"] / 1000).round(1),
                      "Queda en el país": ((g["Producción (t)"] - g["Total exportado (t)"]) / 1000).round(1)})
    lo, hi = g["Exportado (% de la producción)"].min(), g["Exportado (% de la producción)"].max()
    return grafico("exportado", "stacked-column-chart",
                   f"El Paraguay exporta entre el {lo:.0f}% y el {hi:.0f}% del azúcar que produce", w,
                   {"intro": "Producción de azúcar dividida en lo exportado y lo que queda en el país, miles de toneladas.",
                    "number-format": "0,0.0", "number-append": " mil t",
                    **fuente("MIC (producción); FAOSTAT (exportaciones, datos oficiales)", "https://www.fao.org/faostat/es/#data/SCL")},
                   {"custom-colors": {"Exportado": AZUL, "Queda en el país": MENTA}, "show-color-key": True,
                    "grid-lines": "show", "y-grid-format": "0,0", "tooltip-number-format": "0,0.0"},
                   "% exportado: " + "; ".join(f"{a}: {str(x).replace('.', ',')}%" for a, x in zip(g["Año"], g["Exportado (% de la producción)"]))
                   + ". Aproximado: lo exportado en un año puede venir de la zafra anterior, y lo que queda incluye consumo y existencias. "
                   "Sin datos oficiales de producción de 2022 y 2024.", {"transpose": True, "column-format": {"Año": {"type": "text"}}})


def uso_cuota():
    """Uso de la cuota propia de azúcar crudo del Paraguay por año fiscal (tabla 3 de los informes finales del USDA FAS)."""
    g = leer("azucar_uso_cuota")
    guardar(g, "azucar_uso_cuota")
    guardar(leer("azucar_cqe_por_anio_fiscal"), "azucar_cqe_por_anio_fiscal")
    w = pd.DataFrame({"Año fiscal": g["Año fiscal"].astype(str), "Uso de la cuota (%)": g["Uso de la cuota (%)"]})
    bajos = {a: ROSA for a, x in zip(w["Año fiscal"], w["Uso de la cuota (%)"]) if x < 90}
    n90 = int((g["Entradas dentro de la cuota (t valor crudo)"] >= 0.9 * 7258).sum())
    return grafico("uso_cuota", "column-chart",
                   f"El Paraguay usó al menos el 90% de su cuota en {n90} de los últimos {len(g)} años", w,
                   {"intro": "Azúcar que entró a EE. UU. dentro de la cuota propia del Paraguay (7.258 toneladas valor crudo por año), "
                             "% de la cuota. En rosa, los años con menos del 90%.", "number-format": "0.0", "number-append": "%",
                    **fuente("USDA FAS, informes finales de azúcar de cada año fiscal (tabla 3)", "https://www.fas.usda.gov/programs/tariff-rate-quota-trq-program-sugar")},
                   {"base-color": VERDE, "custom-colors": bajos, "show-values": True, "valueLabels": {"show": "always", "format": "0.0"},
                    "value-label-format": "0.0", "grid-lines": "show", "y-grid-format": "0", "custom-range": ["0", "100"]},
                   "El año fiscal de EE. UU. va de octubre a septiembre (2026 = oct. 2025 a sep. 2026). "
                   "La cuota del Paraguay fue de 7.258 t todos estos años.", {"column-format": {"Año fiscal": {"type": "text"}}})


def precio_interno(ruta_ipc=None):
    """Precio del azúcar al consumidor en el país: IPC del BCP (anexo estadístico AE_IPC.xlsx), base dic. 2017 = 100.
    El BCP no publica el azúcar sola: el subgrupo es "Azúcar, dulces y helados" (cuadro 8). Con ruta_ipc se vuelve a extraer."""
    if ruta_ipc:
        c8 = pd.read_excel(ruta_ipc, sheet_name="CUADRO 8", header=None, skiprows=11)
        c3 = pd.read_excel(ruta_ipc, sheet_name="CUADRO 3", header=None, skiprows=10)
        a = pd.DataFrame({"Mes": pd.to_datetime(c8[0], errors="coerce"), "Azúcar, dulces y helados": pd.to_numeric(c8[6], errors="coerce")})
        b = pd.DataFrame({"Mes": pd.to_datetime(c3[0], errors="coerce"), "Alimentación y bebidas no alcohólicas": pd.to_numeric(c3[1], errors="coerce"),
                          "Índice general": pd.to_numeric(c3[13], errors="coerce")})
        g = a.dropna().merge(b.dropna(), on="Mes")
        g["Mes"] = g["Mes"].dt.strftime("%Y-%m")
        for c in g.columns[1:]:
            g[c] = g[c].round(2)
        g["Fuente"] = "BCP, Anexo estadístico del IPC (cuadros 3 y 8), base diciembre 2017 = 100"
        guardar(g, "azucar_ipc_bcp")
    g = leer("azucar_ipc_bcp")
    w = g[g["Mes"] >= "2012-01"].drop(columns="Fuente").copy()
    w["Mes"] = w["Mes"] + "-01"
    u = w.iloc[-1]
    az, ge = u["Azúcar, dulces y helados"], u["Índice general"]
    mes = pd.to_datetime(u["Mes"]).strftime("%m/%Y")
    return grafico("precio_interno", "d3-lines",
                   f"Desde 2017, el azúcar y los dulces subieron un {az - 100:.0f}% en el país; el índice general, un {ge - 100:.0f}%", w,
                   {"intro": "Índice de precios al consumidor, área metropolitana de Asunción, base diciembre de 2017 = 100. "
                             "El BCP no publica el azúcar por separado: forma parte del subgrupo «Azúcar, dulces y helados».",
                    "number-format": "0.0",
                    **fuente("Banco Central del Paraguay, Anexo estadístico del IPC", "https://www.bcp.gov.py/web/institucional/indice-precios-al-consumidor-ipc")},
                   {"custom-colors": {"Azúcar, dulces y helados": ROSA, "Alimentación y bebidas no alcohólicas": VERDE, "Índice general": AZUL},
                    "lines": {c: {"width": "style2", "colorKey": True} for c in ["Azúcar, dulces y helados", "Alimentación y bebidas no alcohólicas", "Índice general"]}, "show-color-key": True, "x-grid": "off", "y-grid": "on",
                    "labeling": "top", "tooltip-number-format": "0.0", "interpolation": "linear",
                    "custom-range-y": ["60", "170"], "y-grid-format": "0", "line-dashes": {}, "connector-lines": False},
                   f"Datos mensuales de enero de 2012 a {mes}. Es el precio que paga el consumidor (azúcar común), "
                   "no el precio de exportación del azúcar orgánica. Un valor de 150 significa un 50% más caro que en diciembre de 2017.")


def precio_cana(ruta_faostat=None):
    """Precio de la caña al productor en el Paraguay: FAOSTAT, precios al productor (PP), valor anual.
    Con ruta_faostat (Prices_E_All_Data_(Normalized).zip de bulks-faostat.fao.org) se vuelve a extraer."""
    if ruta_faostat:
        import zipfile
        z = zipfile.ZipFile(ruta_faostat)
        n = [x for x in z.namelist() if "Normalized" in x and x.endswith(".csv")][0]
        d = pd.read_csv(z.open(n), encoding="latin-1", dtype=str)
        d = d[(d["Area"] == "Paraguay") & (d["Item"] == "Sugar cane") & (d["Months"] == "Annual value")]
        d = d[d["Year"].astype(int) >= 2010]
        t = d.pivot_table(index="Year", columns="Unit", values="Value", aggfunc="first")
        g = pd.DataFrame({"Año": t.index, "Guaraníes por tonelada": t["LCU"].astype(float).round(0).astype(int).values,
                          "Dólares por tonelada": t["USD"].astype(float).round(1).values})
        g["Fuente"] = "FAOSTAT, precios al productor (PP), caña de azúcar, Paraguay, valor anual, dato oficial"
        guardar(g, "azucar_precio_cana")
    g = leer("azucar_precio_cana")
    w = pd.DataFrame({"Año": g["Año"], "Miles de guaraníes por tonelada": (g["Guaraníes por tonelada"] / 1000).round(0)})
    a0, a1 = g.iloc[0], g.iloc[-1]
    usd = lambda f: f"{f['Dólares por tonelada']:.1f}".replace(".", ",")
    return grafico("precio_cana", "column-chart",
                   f"El precio de la caña al productor pasó de {a0['Guaraníes por tonelada']/1000:.0f} mil a "
                   f"{a1['Guaraníes por tonelada']/1000:.0f} mil guaraníes por tonelada entre {a0['Año']} y {a1['Año']}", w,
                   {"intro": "Precio que recibe el productor por la caña de azúcar, promedio anual, miles de guaraníes corrientes por tonelada.",
                    "number-format": "0,0", **fuente("FAOSTAT, precios al productor (PP)", "https://www.fao.org/faostat/es/#data/PP")},
                   {"base-color": VERDE, "show-values": True, "valueLabels": {"show": "always", "format": "0,0"},
                    "value-label-format": "0,0", "grid-lines": "show", "y-grid-format": "0,0"},
                   "Guaraníes de cada año, sin descontar la inflación. En dólares, el precio fue de "
                   f"{usd(a0)} USD/t en {a0['Año']}, {usd(g.loc[g['Dólares por tonelada'].idxmax()])} en "
                   f"{g.loc[g['Dólares por tonelada'].idxmax(), 'Año']} (el más alto) y {usd(a1)} en {a1['Año']}.", {"column-format": {"Año": {"type": "text"}}})


def tablas():
    guardar(X["T_destinos_2025"].assign(País=["Estados Unidos", "Suiza", "Alemania", "Canadá", "Países Bajos", "Francia", "Perú", "Bélgica"]),
            "azucar_destinos_2025")
    guardar(X["T_cuota_y_uso"], "azucar_cuota_y_uso")
    guardar(X["T_aranceles_adicionales"], "azucar_aranceles_adicionales")


if __name__ == "__main__":
    tablas()
    produccion()
    exportado()
    exportaciones()
    arancel_por_via()
    eeuu_por_via()
    participacion()
    margen()
    arancel_efectivo()
    mensual()
    uso_cuota()
    precio_interno()
    rendimiento()
    precio_cana()
    cana()
    mapa()
