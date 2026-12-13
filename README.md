# Comparativa electoral por mesas

El módulo `elecciones_puertollano.comparativa_mesas` compara las elecciones
generales de 2023 y 2026 y las municipales de 2023 a partir de los libros XLSM
de `Datos/`. Genera un informe Excel con el resumen de cada elección, los
resultados y candidaturas por mesa y los cambios entre las dos elecciones
generales. Las municipales se muestran por separado porque son otro tipo de
elección. En la participación agregada se cuentan solo los votos de mesas con
censo registrado; las mesas sin censo quedan indicadas y su porcentaje se deja
vacío.

Desde la raíz del proyecto:

```powershell
python .\src\elecciones_puertollano\comparativa_mesas.py
```

El informe se guarda en `comparativa_mesas.xlsx`. Se pueden indicar rutas
alternativas con `--datos` y `--salida`.

## Comparativa por distritos

El informe por distritos agrupa los mismos datos por el código `DIS` y contiene
un resumen para cada distrito y elección, los votos por candidatura y los
cambios entre las dos elecciones generales. Se genera desde la raíz con:

```powershell
python .\src\elecciones_puertollano\comparativa_distritos.py
```

El resultado se guarda en `comparativa_distritos.xlsx`; también admite las
opciones `--datos` y `--salida`.

## Comparativa por colegios electorales completos

El informe por colegios agrupa todas las mesas de cada lugar electoral y
contiene los totales de censo, participación, votos válidos y candidaturas,
además del detalle de sus mesas y los cambios entre Generales 2023 y 2026.
Las denominaciones que cambian entre libros se normalizan para mantener la
misma clave de colegio. También incorpora el domicilio, nombre oficial y
secciones de cada uno de los 21 locales.

```powershell
python .\src\elecciones_puertollano\comparativa_colegios.py
```

El resultado se guarda en `comparativa_colegios.xlsx`; también admite las
opciones `--datos` y `--salida`.

## Comparativa por barriadas

El informe por barriadas conserva los códigos completos de mesa y une las
correspondencias verificadas en el plano municipal y la Fase 0. Las nueve
barriadas con mesas asignadas contienen las 66 mesas una sola vez. Incluye
Ciudad Jardín y El Villar como referencias sin mesa propia dentro de las mesas
02-008-U y 04-010-U.

```powershell
python .\src\elecciones_puertollano\comparativa_por_barrios.py
```

El resultado se guarda en `comparativa_por_barrios.xlsx`; admite las opciones
`--datos` y `--salida`.

## Comparativa de participación y abstención por mesa

El informe incluye, por mesa, porcentajes y recuentos de participación y
abstención para las municipales de 2023 y las elecciones generales de 2023 y
2026. Añade variaciones entre elecciones en votantes, abstenciones y puntos
porcentuales. Se genera desde la raíz con:

```powershell
python .\src\elecciones_puertollano\comparativa_abstención_y_paritcipación.py
```

El resultado se guarda en `comparativa_abstencion_participacion.xlsx`; se
pueden indicar otras rutas con `--datos` y `--salida`.

## Índice de volatilidad electoral

`indice_volatilidad.py` calcula el índice de Pedersen por mesa entre las
elecciones generales de 2023 y 2026 y ordena las mesas desde la más volátil.
Incluye también las variaciones de participación, votantes y cuota de cada
candidatura. Se genera desde la raíz con:

```powershell
python .\src\elecciones_puertollano\indice_volatilidad.py
```

El informe se guarda en `indice_volatilidad.xlsx`. El índice refleja cambios
agregados en las cuotas por mesa, no permite identificar cambios de voto de
personas concretas; las municipales quedan fuera por ser otro tipo de elección.
Una volatilidad alta tampoco demuestra por sí sola que una mesa decidiera el
resultado: debe interpretarse junto con los márgenes electorales.

## Clasificación de mesas

`clasificación_por_mesas.py` agrupa las mesas en bastiones de PSOE/PP (cuota
superior al 45 % en Generales 2026), competitivas (menos de 10 puntos entre las
dos candidaturas más votadas) y volátiles (Pedersen superior al 10 % entre las
elecciones generales de 2023 y 2026). Los grupos pueden solaparse. El informe
cuenta los electores con el censo conocido de 2026 y muestra aparte la mesa
cuyo censo falta.

```powershell
python .\src\elecciones_puertollano\clasificación_por_mesas.py
```

El resultado se guarda en `clasificacion_por_mesas.xlsx`. Se pueden indicar
otras rutas con `--datos` y `--salida`.

## Ranking de cambios por mesa

`ranking_cambios.py` compara Generales 2023 con Generales 2026. Ordena las
subidas de PP, PSOE y VOX y las caídas de cada candidatura por variación de
cuota en puntos porcentuales; también muestra cambios brutos de votos, censo y
participación. Las candidaturas se comparan por el nombre de los libros y no
se armonizan cambios de coalición o denominación.

```powershell
python .\src\elecciones_puertollano\ranking_cambios.py
```

El informe se guarda en `ranking_cambios.xlsx`; acepta las opciones `--datos`
y `--salida`.

## Estudio por partidos políticos

`comparativa_partidos_politicos.py` muestra votos, cuotas y puestos por
candidatura en cada elección, compara la evolución de las Generales 2023 a
2026 y aporta el detalle por mesa. Las municipales aparecen por separado y no
se mezclan con la evolución de las generales.

```powershell
python .\src\elecciones_puertollano\comparativa_partidos_politicos.py
```

El informe se guarda en `comparativa_partidos_politicos.xlsx`; acepta las
opciones `--datos` y `--salida`.

## Gráficos de los estudios

`gráficos.py` genera doce gráficos en PNG y un PDF multipágina que reúnen
participación, abstención, resultados por candidatura, comparativas por
distrito y mesa, volatilidad, cambios de cuota, clasificación y distribución
de todos los votos por los 21 colegios. También incluye una comparación
Municipales 2023 / Generales 2026 mediante dos anillos por colegio y una
comparativa de las nueve barriadas con mesas asignadas. Se ejecuta desde la
raíz con:

```powershell
python .\src\elecciones_puertollano\gráficos.py
```

Los archivos se guardan en `graficos_estudios/`; se pueden indicar otras rutas
con `--datos` y `--salida`.