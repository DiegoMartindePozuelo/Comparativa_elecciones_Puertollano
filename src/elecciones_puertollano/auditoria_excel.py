"""Audita archivos Excel sin modificar los libros originales."""

from __future__ import annotations

import argparse
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, Sequence

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


# Codigos de error que Excel puede guardar como texto dentro de una celda.
ERROR_CODES = {"#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!"}
# Tipos de libro admitidos por esta auditoria.
EXCEL_SUFFIXES = {".xlsx", ".xlsm", ".xltx", ".xltm"}


@dataclass(frozen=True)
class Hallazgo:
    # Representa una observacion individual que despues se escribe en el informe.
    ruta: str
    hoja: str
    celda: str
    tipo: str
    detalle: str


@dataclass(frozen=True)
class ResultadoLibro:
    # Resume los resultados obtenidos al analizar un libro completo.
    ruta: str
    hojas: int
    hojas_ocultas: tuple[str, ...]
    formulas: int
    errores: int
    enlaces_externos: int
    nombres_referencia: int
    tablas_pandas: int
    filas_pandas: int
    columnas_pandas: int
    hallazgos: tuple[Hallazgo, ...]


def _libros_excel(raiz: Path, salida: Path | None = None) -> list[Path]:
    # Convierte una ruta de carpeta o archivo en una lista ordenada de libros.
    if raiz.is_file():
        libros = [raiz] if raiz.suffix.lower() in EXCEL_SUFFIXES else []
    else:
        libros = [
            ruta
            for ruta in raiz.rglob("*")
            if ruta.is_file()
            and ruta.suffix.lower() in EXCEL_SUFFIXES
            and ".venv" not in ruta.parts
            and "__pycache__" not in ruta.parts
        ]

    if salida is not None:
        salida_resuelta = salida.resolve()
        libros = [ruta for ruta in libros if ruta.resolve() != salida_resuelta]
    return sorted(libros, key=lambda ruta: str(ruta).lower())


def _nombre_referencia_invalido(workbook: Workbook) -> list[str]:
    # Revisa nombres definidos por el usuario que puedan contener referencias de error.
    invalidos: list[str] = []
    for nombre in workbook.defined_names.values():
        destino = getattr(nombre, "attr_text", "") or ""
        if any(codigo in destino.upper() for codigo in ERROR_CODES):
            invalidos.append(f"{nombre.name}: {destino}")
    return invalidos


def _auditar_con_pandas(
    ruta: Path,
    hallazgos: list[Hallazgo],
) -> tuple[int, int, int]:
    # Lectura complementaria con pandas: sirve para validar tablas y duplicados.
    tablas = 0
    filas = 0
    columnas = 0

    try:
        libro_pandas = pd.ExcelFile(ruta, engine="openpyxl")
    except Exception as exc:
        hallazgos.append(
            Hallazgo(str(ruta), "", "", "Error de lectura pandas", str(exc))
        )
        return tablas, filas, columnas

    try:
        for nombre_original in libro_pandas.sheet_names:
            nombre = (
                nombre_original
                if isinstance(nombre_original, str)
                else str(nombre_original)
            )
            try:
                tabla = pd.read_excel(
                    libro_pandas,
                    sheet_name=nombre,
                    dtype=object,
                )
                tablas += 1
                filas += len(tabla)
                columnas += len(tabla.columns)

                # Un duplicado completo puede indicar registros repetidos por error.
                if tabla.duplicated(keep=False).any():
                    duplicadas = int(tabla.duplicated(keep=False).sum())
                    hallazgos.append(
                        Hallazgo(
                            str(ruta),
                            nombre,
                            "",
                            "Filas duplicadas",
                            f"Pandas detectó {duplicadas} fila(s) duplicada(s)",
                        )
                    )

                encabezados = pd.read_excel(
                    libro_pandas,
                    sheet_name=nombre,
                    header=None,
                    nrows=1,
                    dtype=object,
                )
                if not encabezados.empty:
                    valores = [
                        valor
                        for valor in encabezados.iloc[0].tolist()
                        if not pd.isna(valor)
                    ]
                    duplicados = len(valores) - len(set(str(valor) for valor in valores))
                    if duplicados:
                        hallazgos.append(
                            Hallazgo(
                                str(ruta),
                                nombre,
                                "",
                                "Encabezados duplicados",
                                f"Pandas encontró {duplicados} encabezado(s) repetido(s)",
                            )
                        )
            except Exception as exc:
                hallazgos.append(
                    Hallazgo(
                        str(ruta),
                        nombre,
                        "",
                        "Error de lectura pandas",
                        str(exc),
                    )
                )
    finally:
        libro_pandas.close()

    return tablas, filas, columnas


def auditar_libro(ruta: Path) -> ResultadoLibro:
    # Analiza un libro con OpenPyXL y añade tambien una lectura de validacion.
    hallazgos: list[Hallazgo] = []

    try:
        workbook = load_workbook(
            ruta,
            data_only=False,
            keep_vba=ruta.suffix.lower() == ".xlsm",
            keep_links=True,
        )
    except Exception as exc:
        return ResultadoLibro(
            ruta=str(ruta),
            hojas=0,
            hojas_ocultas=(),
            formulas=0,
            errores=1,
            enlaces_externos=0,
            nombres_referencia=0,
            tablas_pandas=0,
            filas_pandas=0,
            columnas_pandas=0,
            hallazgos=(Hallazgo(str(ruta), "", "", "Error de lectura", str(exc)),),
        )

    hojas_ocultas = tuple(
        nombre for nombre in workbook.sheetnames if workbook[nombre].sheet_state != "visible"
    )
    # Las hojas ocultas no suelen mostrarse al abrir el libro, pero siguen publicandose.
    for nombre in hojas_ocultas:
        hallazgos.append(
            Hallazgo(str(ruta), nombre, "", "Hoja oculta", "La hoja no es visible")
        )

    enlaces = len(getattr(workbook, "_external_links", []))
    if enlaces:
        hallazgos.append(
            Hallazgo(
                str(ruta),
                "",
                "",
                "Enlaces externos",
                f"El libro contiene {enlaces} enlace(s) externo(s)",
            )
        )

    nombres_invalidos = _nombre_referencia_invalido(workbook)
    for nombre in nombres_invalidos:
        hallazgos.append(Hallazgo(str(ruta), "", "", "Nombre inválido", nombre))

    tablas_pandas, filas_pandas, columnas_pandas = _auditar_con_pandas(
        ruta,
        hallazgos,
    )

    formulas = 0
    workbook_valores = None
    # data_only=True recupera resultados almacenados por Excel, no el texto de las formulas.
    try:
        workbook_valores = load_workbook(
            ruta,
            data_only=True,
            keep_vba=ruta.suffix.lower() == ".xlsm",
            keep_links=False,
        )
    except Exception:
        workbook_valores = None

    for nombre in workbook.sheetnames:
        hoja = workbook[nombre]
        hoja_valores = workbook_valores[nombre] if workbook_valores is not None else None

        for fila in hoja.iter_rows():
            for celda in fila:
                valor = celda.value
                # Las formulas empiezan por "=" y se cuentan sin modificar el libro.
                if isinstance(valor, str) and valor.startswith("="):
                    formulas += 1

                if isinstance(valor, str) and valor.strip() in ERROR_CODES:
                    hallazgos.append(
                        Hallazgo(
                            str(ruta),
                            nombre,
                            celda.coordinate,
                            "Valor de error",
                            valor.strip(),
                        )
                    )

                if hoja_valores is not None and celda.data_type == "f":
                    try:
                        valor_cached = hoja_valores[celda.coordinate].value
                    except (KeyError, AttributeError):
                        valor_cached = None
                    if isinstance(valor_cached, str) and valor_cached.strip() in ERROR_CODES:
                        hallazgos.append(
                            Hallazgo(
                                str(ruta),
                                nombre,
                                celda.coordinate,
                                "Resultado de fórmula",
                                valor_cached.strip(),
                            )
                        )

    total_hojas = len(workbook.sheetnames)
    workbook.close()
    if workbook_valores is not None:
        workbook_valores.close()

    errores = sum(
        1
        for hallazgo in hallazgos
        if hallazgo.tipo in {
            "Valor de error",
            "Resultado de fórmula",
            "Error de lectura",
            "Error de lectura pandas",
        }
    )
    return ResultadoLibro(
        ruta=str(ruta),
        hojas=total_hojas,
        hojas_ocultas=hojas_ocultas,
        formulas=formulas,
        errores=errores,
        enlaces_externos=enlaces,
        nombres_referencia=len(nombres_invalidos),
        tablas_pandas=tablas_pandas,
        filas_pandas=filas_pandas,
        columnas_pandas=columnas_pandas,
        hallazgos=tuple(hallazgos),
    )


def auditar_todos(
    raiz: Path,
    salida: Path | None = None,
) -> tuple[list[ResultadoLibro], list[Path]]:
    # Recorre todos los libros elegidos y conserva los resultados separados por libro.
    resultados: list[ResultadoLibro] = []
    faltantes: list[Path] = []
    if raiz.is_file() and not raiz.exists():
        faltantes.append(raiz)
        return resultados, faltantes

    for ruta in _libros_excel(raiz, salida):
        resultados.append(auditar_libro(ruta))
    return resultados, faltantes


def _encabezado(fila) -> None:
    # Aplica formato visual uniforme a una fila de encabezados.
    for celda in fila:
        celda.font = Font(bold=True, color="FFFFFF")
        celda.fill = PatternFill("solid", fgColor="1F4E78")
        celda.alignment = Alignment(horizontal="center")


def crear_informe(
    resultados: Iterable[ResultadoLibro],
    salida: Path,
    raiz: Path,
) -> Path:
    # Construye el Excel final con resumen, problemas y relacion de hojas.
    resultados = list(resultados)
    salida.parent.mkdir(parents=True, exist_ok=True)

    workbook = Workbook()
    resumen = workbook.active
    assert resumen is not None
    resumen.title = "Resumen"
    resumen.append(["Auditoría de archivos Excel"])
    resumen.append(["Raíz auditada", str(raiz)])
    resumen.append(["Libros encontrados", len(resultados)])
    resumen.append([
        "Libros con hallazgos",
        sum(1 for resultado in resultados if resultado.hallazgos),
    ])
    resumen.append([
        "Total de fórmulas",
        sum(resultado.formulas for resultado in resultados),
    ])
    resumen.append([
        "Total de errores",
        sum(resultado.errores for resultado in resultados),
    ])
    resumen.append([
        "Filas leídas por pandas",
        sum(resultado.filas_pandas for resultado in resultados),
    ])
    resumen.append([
        "Tablas/hojas leídas por pandas",
        sum(resultado.tablas_pandas for resultado in resultados),
    ])
    resumen.append([])
    resumen.append([
        "Libro",
        "Hojas",
        "Hojas ocultas",
        "Fórmulas",
        "Errores",
        "Enlaces externos",
        "Nombres inválidos",
        "Tablas pandas",
        "Filas pandas",
        "Columnas pandas",
    ])
    _encabezado(resumen[10])

    for resultado in resultados:
        resumen.append([
            resultado.ruta,
            resultado.hojas,
            len(resultado.hojas_ocultas),
            resultado.formulas,
            resultado.errores,
            resultado.enlaces_externos,
            resultado.nombres_referencia,
            resultado.tablas_pandas,
            resultado.filas_pandas,
            resultado.columnas_pandas,
        ])

    problemas = workbook.create_sheet("Problemas")
    # Esta hoja concentra hallazgos con libro, hoja y celda cuando procede.
    problemas.append(["Libro", "Hoja", "Celda", "Tipo", "Detalle"])
    _encabezado(problemas[1])
    for resultado in resultados:
        for hallazgo in resultado.hallazgos:
            problemas.append([
                hallazgo.ruta,
                hallazgo.hoja,
                hallazgo.celda,
                hallazgo.tipo,
                hallazgo.detalle,
            ])

    hojas = workbook.create_sheet("Hojas")
    # Esta hoja permite revisar el estado visible, oculta o muy oculto de cada hoja.
    hojas.append(["Libro", "Hoja", "Estado"])
    _encabezado(hojas[1])
    for resultado in resultados:
        workbook_libro = None
        try:
            workbook_libro = load_workbook(
                resultado.ruta,
                read_only=True,
                data_only=True,
                keep_vba=Path(resultado.ruta).suffix.lower() == ".xlsm",
            )
            for nombre in workbook_libro.sheetnames:
                hoja_libro = workbook_libro[nombre]
                assert hoja_libro is not None
                hojas.append([
                    resultado.ruta,
                    nombre,
                    hoja_libro.sheet_state,
                ])
        except Exception as exc:
            hojas.append([resultado.ruta, "", f"No se pudo leer: {exc}"])
        finally:
            if workbook_libro is not None:
                workbook_libro.close()

    for hoja in (resumen, problemas, hojas):
        for columna in range(1, hoja.max_column + 1):
            maxima = 12
            letra = get_column_letter(columna)
            for celda in hoja[letra]:
                if celda.value is not None:
                    maxima = max(maxima, min(len(str(celda.value)) + 2, 80))
            hoja.column_dimensions[letra].width = maxima
        hoja.freeze_panes = "A2"
        hoja.auto_filter.ref = hoja.dimensions

    workbook.save(salida)
    workbook.close()
    return salida


def main(argv: Sequence[str] | None = None) -> None:
    # Punto de entrada del comando uv; permite cambiar raiz y ruta de salida.
    project_root = Path(__file__).resolve().parents[2]
    parser = argparse.ArgumentParser(
        description="Audita fórmulas, errores, hojas ocultas y enlaces externos en Excel."
    )
    parser.add_argument(
        "--raiz",
        type=Path,
        default=project_root,
        help="Archivo Excel o carpeta a auditar (por defecto: raíz del proyecto).",
    )
    parser.add_argument(
        "--salida",
        type=Path,
        default=project_root / "auditoria_excel.xlsx",
        help="Ruta del informe generado.",
    )
    args = parser.parse_args(argv)
    resultados, faltantes = auditar_todos(args.raiz, args.salida)
    salida = crear_informe(resultados, args.salida, args.raiz)

    if faltantes:
        print(f"La ruta indicada no existe: {faltantes[0]}")
    print(f"Libros analizados: {len(resultados)}")
    print(f"Informe creado: {salida}")


if __name__ == "__main__":
    main()