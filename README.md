# Productos estrella del Paraguay

[![DOI](https://zenodo.org/badge/github/1482614519.svg)](https://doi.org/10.5281/zenodo.24833977)

Productos que el Paraguay vende al mundo, contados de punta a punta: dónde se producen, a quién se venden, qué reglas
tienen que cumplir para entrar a cada mercado y qué está cambiando. Con datos públicos, gráficos interactivos
(Datawrapper), esquemas y cuadros para descargar en CSV y Excel.

**Página:** [silvia-mov.github.io/productos-estrella-paraguay](https://silvia-mov.github.io/productos-estrella-paraguay/)

## Productos

| Producto | Qué incluye |
|---|---|
| Azúcar orgánica | Caña por distrito (Censo Agropecuario 2022), producción, exportaciones 2011–2026, las tres vías de entrada a EE. UU., la cuota y su reparto, aranceles 2025–2026, margen de preferencia relativo, el azúcar en el MERCOSUR |
| Próximamente | Otros productos |

## Cómo está organizado

```
index.html          la página
datos/              cada cuadro en CSV y en Excel; azucar_todos_los_datos.xlsx reúne todas las series con sus fuentes
azucar.py           escribe los CSV y Excel y crea o actualiza los gráficos de Datawrapper
datawrapper_ids.json  número de cada gráfico en Datawrapper
```

Para rehacer los gráficos: `python azucar.py` (necesita la clave de la API de Datawrapper en `DATAWRAPPER_TOKEN`).

Para actualizar las importaciones de EE. UU. (U.S. Census Bureau): `python census_azucar.py` y después `python azucar.py`.
Necesita una clave gratuita de la API del Census en la variable de entorno `CENSUS_KEY`; la clave no se guarda en ningún
archivo. Las respuestas originales quedan en `census_crudo/` (no se suben al repositorio), con el registro de cada consulta.

## Fuentes principales

BCP (SICEX); MIC (resoluciones y respuestas a solicitudes de acceso a la información pública); MAG (Censo
Agropecuario Nacional 2022); VUE; U.S. Census Bureau; USITC; USTR; CBP; USDA; FAOSTAT; normativa del MERCOSUR.
La lista completa está al pie de la página.

> **Aviso.** Proyecto independiente, elaborado con datos públicos. No representa la posición ni cuenta con el
> respaldo de ninguna institución pública ni de ningún gobierno.

## Cómo citar

> Ortiz Valenzano, S. M. (2026). *Productos estrella del Paraguay: azúcar orgánica, de la caña al mercado de Estados Unidos* [Conjunto de datos]. Zenodo. https://doi.org/10.5281/zenodo.24833977

El DOI lleva siempre a la última versión archivada en Zenodo.

## Licencia

[CC BY 4.0](LICENSE): se puede copiar, adaptar y usar citando la fuente.
