"""Compara dos hojas Excel mediante una columna clave."""

from __future__ import annotations

import argparse
from pathlib import Path
from typing import Sequence

import pandas as pd
from pandas.api.types import is_number


def limpiar_serie(serie: pd.Series) -> pd.Series:
    """Elimina espacios externos de valores texto."""
    # Solo se normalizan textos; numeros, fechas y booleanos no se modifican.
    if serie.dtype == object:
        return serie.apply(
            lambda valor: valor.strip() if isinstance(valor, str) else valor
        )
    return serie


def _validar_clave(
    df: pd.DataFrame,
    columna_clave: str,
    nombre: str,
) -> None:
    # La clave debe existir, estar completa y ser unica para alinear las filas.
    if columna_clave not in df.columns:
        raise ValueError(
            f"La columna clave '{columna_clave}' no existe en la hoja "
            f"'{nombre}'."
        )

    if df[columna_clave].isna().any():
        raise ValueError(
            f"La columna clave '{columna_clave}' contiene valores vacíos "
            f"en '{nombre}'."
        )

    duplicados = df.loc[
        df[columna_clave].duplicated(keep=False),
        columna_clave,
    ].drop_duplicates().tolist()
    if duplicados:
        raise ValueError(
            f"La columna clave '{columna_clave}' contiene valores "
            f"duplicados en '{nombre}': {duplicados}"
        )


def _claves_ordenadas(valores: set[object]) -> list[object]:
    # Ordena por texto para hacer reproducible el informe aunque la clave sea mixta.
    return sorted(valores, key=lambda valor: str(valor))


def _es_nulo(valor: object) -> bool:
    # Convierte el resultado de pandas.isna en un booleano Python fiable.
    resultado = pd.isna(valor)
    if isinstance(resultado, bool):
        return resultado
    return str(resultado).lower() == "true"


def comparar_hojas_excel(
    archivo_antes: str | Path,
    hoja_antes: str,
    archivo_despues: str | Path,
    hoja_despues: str,
    columna_clave: str,
    archivo_salida: str | Path = "reporte_diferencias.xlsx",
) -> dict[str, pd.DataFrame]:
    """Genera un informe de diferencias entre dos hojas."""
    # Se leen ambas hojas como texto/objetos para evitar cambios de tipo innecesarios.
    antes = pd.read_excel(archivo_antes, sheet_name=hoja_antes, dtype=object)
    despues = pd.read_excel(archivo_despues, sheet_name=hoja_despues, dtype=object)

    _validar_clave(antes, columna_clave, hoja_antes)
    _validar_clave(despues, columna_clave, hoja_despues)

    # Eliminar espacios de texto reduce falsos cambios sin tocar los demas tipos.
    antes = antes.copy()
    despues = despues.copy()
    for columna in antes.columns:
        antes[columna] = limpiar_serie(antes[columna])
    for columna in despues.columns:
        despues[columna] = limpiar_serie(despues[columna])

    antes = antes.set_index(columna_clave)
    despues = despues.set_index(columna_clave)

    # Clasifica claves eliminadas, anadidas y presentes en ambos libros.
    claves_antes = set(antes.index)
    claves_despues = set(despues.index)
    eliminadas = _claves_ordenadas(claves_antes - claves_despues)
    añadidas = _claves_ordenadas(claves_despues - claves_antes)
    comunes = _claves_ordenadas(claves_antes & claves_despues)

    columnas_antes = set(antes.columns)
    columnas_despues = set(despues.columns)
    columnas_comunes = [
        columna
        for columna in antes.columns
        if columna in columnas_despues
    ]

    df_eliminadas = (
        antes.loc[eliminadas].reset_index()
        if eliminadas
        else pd.DataFrame(columns=[columna_clave, *antes.columns])
    )
    df_añadidas = (
        despues.loc[añadidas].reset_index()
        if añadidas
        else pd.DataFrame(columns=[columna_clave, *despues.columns])
    )

    # Solo compara columnas presentes en ambas hojas y actualiza valores por clave.
    cambios_celdas: list[dict[str, object]] = []
    for clave in comunes:
        for columna in columnas_comunes:
            valor_antes = antes.at[clave, columna]
            valor_despues = despues.at[clave, columna]

            # Dos nulos se consideran iguales; un nulo frente a un valor es un cambio.
            antes_es_nulo = _es_nulo(valor_antes)
            despues_es_nulo = _es_nulo(valor_despues)
            iguales = (
                antes_es_nulo and despues_es_nulo
            ) or (
                not antes_es_nulo
                and not despues_es_nulo
                and valor_antes == valor_despues
            )
            if iguales:
                continue

            diferencia_numerica: int | float | None = None
            # Calcula DESPUES menos ANTES solo cuando ambos valores son numericos.
            if (
                is_number(valor_antes)
                and not isinstance(valor_antes, bool)
                and is_number(valor_despues)
                and not isinstance(valor_despues, bool)
            ):
                diferencia_numerica = (
                    float(str(valor_despues)) - float(str(valor_antes))
                )

            cambios_celdas.append({
                columna_clave: clave,
                "columna": columna,
                "valor_antes": valor_antes,
                "valor_despues": valor_despues,
                "diferencia_numerica": diferencia_numerica,
            })

    df_modificadas = (
        pd.DataFrame(cambios_celdas)
        if cambios_celdas
        else pd.DataFrame(columns=[
            columna_clave,
            "columna",
            "valor_antes",
            "valor_despues",
            "diferencia_numerica",
        ])
    )

    # El resumen ofrece una vista rapida antes de abrir las hojas detalladas.
    resumen = pd.DataFrame([
        {"metrica": "Filas en hoja ANTES", "total": len(antes)},
        {"metrica": "Filas en hoja DESPUES", "total": len(despues)},
        {"metrica": "Filas eliminadas", "total": len(df_eliminadas)},
        {"metrica": "Filas añadidas", "total": len(df_añadidas)},
        {"metrica": "Celdas modificadas", "total": len(df_modificadas)},
        {
            "metrica": "Columnas solo en ANTES",
            "total": ", ".join(sorted(str(columna) for columna in columnas_antes - columnas_despues))
            or "Ninguna",
        },
        {
            "metrica": "Columnas solo en DESPUES",
            "total": ", ".join(sorted(str(columna) for columna in columnas_despues - columnas_antes))
            or "Ninguna",
        },
    ])

    salida = Path(archivo_salida)
    salida.parent.mkdir(parents=True, exist_ok=True)
    # Cada hoja de salida separa un tipo de diferencia para revisarla con claridad.
    with pd.ExcelWriter(salida, engine="openpyxl") as writer:
        resumen.to_excel(writer, sheet_name="Resumen", index=False)
        df_modificadas.to_excel(
            writer,
            sheet_name="Celdas_Modificadas",
            index=False,
        )
        df_añadidas.to_excel(
            writer,
            sheet_name="Filas_Añadidas",
            index=False,
        )
        df_eliminadas.to_excel(
            writer,
            sheet_name="Filas_Eliminadas",
            index=False,
        )

    return {
        "resumen": resumen,
        "modificadas": df_modificadas,
        "añadidas": df_añadidas,
        "eliminadas": df_eliminadas,
    }


def main(argv: Sequence[str] | None = None) -> None:
    # Punto de entrada del comando uv; convierte argumentos y escribe el informe.
    project_root = Path(__file__).resolve().parents[2]
    parser = argparse.ArgumentParser(
        description="Compara dos hojas Excel usando una columna clave.",
    )
    parser.add_argument("--antes", required=True, type=Path)
    parser.add_argument("--hoja-antes", required=True)
    parser.add_argument("--despues", required=True, type=Path)
    parser.add_argument("--hoja-despues", required=True)
    parser.add_argument("--clave", required=True)
    parser.add_argument(
        "--salida",
        type=Path,
        default=project_root / "reporte_diferencias.xlsx",
    )
    args = parser.parse_args(argv)

    resultados = comparar_hojas_excel(
        archivo_antes=args.antes,
        hoja_antes=args.hoja_antes,
        archivo_despues=args.despues,
        hoja_despues=args.hoja_despues,
        columna_clave=args.clave,
        archivo_salida=args.salida,
    )
    print(resultados["resumen"].to_string(index=False))
    print(f"\nInforme creado: {args.salida}")


if __name__ == "__main__":
    main()