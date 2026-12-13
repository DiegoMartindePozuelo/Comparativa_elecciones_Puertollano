"""Compara los resultados electorales de Puertollano por colegio completo."""

from __future__ import annotations

import argparse
import sys
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Sequence

from openpyxl import Workbook

if __package__:
    from .comparativa_mesas import (
        COMMON_PARTIES,
        ELECTIONS,
        MesaResult,
        _append_table,
        _ratio,
        _read_election,
    )
else:
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
    from elecciones_puertollano.comparativa_mesas import (
        COMMON_PARTIES,
        ELECTIONS,
        MesaResult,
        _append_table,
        _ratio,
        _read_election,
    )


PLACE_ALIASES = {
    "ASOC LAS MERCEDES": "LAS MERCEDES",
    "CSP LAS MERCEDES": "LAS MERCEDES",
    "CALDERON DL BARCA": "CALDERON DE LA BARCA",
    "GINES DE LOS RIOS": "GINER DE LOS RIOS",
    "GONZALO DE BERCEO": "GONZALO BERCEO",
    "INMACULADA EMPETROL": "INMACULADA",
    "INMACULADA REPSOL": "INMACULADA",
}

PLACE_DETAILS = {
    "GONZALO BERCEO": ("Colegio Público Gonzalo de Berceo", "Calle San José, 1"),
    "JIMENEZ AVENDANO": ("C.P. D. Jiménez Avendaño – Antiguo P. Manjón", "Calle Cañerías, 14"),
    "JUAN RAMON JIMENEZ": ("Colegio Público Juan Ramón Jiménez", "Calle Paraguay, 2"),
    "MIREIA BELMONTE": ("C.P. Mireia Belmonte – Antiguo Menéndez Pelayo", "Calle Palomar, 2"),
    "LAS MERCEDES": ("Centro Social Polivalente Las Mercedes", "Calle Pelayo, 5"),
    "TIERNO GALVAN": ("Colegio Público Tierno Galván", "Calle Talavera Baja, 25"),
    "VIRGEN DE GRACIA": ("I.E.S. Virgen de Gracia – Antigua Escuela de Maestría", "Paseo San Gregorio, 82"),
    "CERVANTES": ("Colegio Público Cervantes", "Calle San Juan, 2"),
    "LEONARDO DA VINCI": ("I.E.S. Leonardo Da Vinci", "Calle Fernando el Santo, 86"),
    "RAMON Y CAJAL": ("Colegio Público Ramón y Cajal", "Calle Alejandro Prieto, 3"),
    "SALESIANOS": ("Colegio San Juan Bosco – Salesianos", "Calle Portugal, 1"),
    "INMACULADA": ("Colegio Inmaculada – Repsol", "Calle Valencia, 14"),
    "GINER DE LOS RIOS": ("C.P. Giner de los Ríos", "Paseo San Gregorio, 84"),
    "ANGEL ANDRADE": ("C.P. Ángel Andrade", "Calle Socuéllamos, 49"),
    "VICENTE ALEIXANDRE": ("C.P. Vicente Aleixandre", "Calle Valdepeñas, 1"),
    "MIGUEL DE UNAMUNO": ("C.P. Miguel de Unamuno", "Calle Piedrabuena, 5"),
    "SANTA BARBARA": ("Colegio Santa Bárbara", "Calle Fulgencio Arias, 25"),
    "CALDERON DE LA BARCA": ("Colegio Público Calderón de la Barca", "Calle Escuelas, 14"),
    "CALDERON ANEXO": ("Anexo C.P. Calderón de la Barca", "Calle Brasil, 5"),
    "GALILEO GALILEI": ("I.E.S. Galileo Galilei", "Avenida Andalucía, s/n"),
    "DOCTOR LIMON": ("Colegio Público Doctor Limón", "Plaza Francisco Giner de los Ríos, 1"),
}


@dataclass(frozen=True)
class CollegeResult:
    name: str
    canonical_name: str
    official_name: str
    address: str
    mesa_count: int
    censused_mesa_count: int
    census: int
    voters: int
    registered_voters: int
    abstentions: int
    valid_votes: int
    candidate_votes: int
    blank_votes: int
    null_votes: int
    parties: dict[str, int]


def _canonical_place(name: str) -> str:
    normalized = unicodedata.normalize("NFKD", name.upper().strip())
    normalized = "".join(
        character for character in normalized
        if not unicodedata.combining(character)
    )
    normalized = " ".join(
        normalized.replace("-", " ").replace(".", " ").replace(",", " ").split()
    )
    if normalized.startswith("INMACULADA "):
        normalized = "INMACULADA"
    return PLACE_ALIASES.get(normalized, normalized)


def _aggregate_colleges(
    results: Sequence[MesaResult],
) -> dict[str, CollegeResult]:
    grouped: dict[str, list[MesaResult]] = {}
    display_names: dict[str, str] = {}
    for result in results:
        key = _canonical_place(result.polling_place)
        grouped.setdefault(key, []).append(result)
        display_names.setdefault(key, result.polling_place)

    colleges: dict[str, CollegeResult] = {}
    for key, mesas in grouped.items():
        parties: dict[str, int] = {}
        for mesa in mesas:
            for name, result in mesa.parties.items():
                parties[name] = parties.get(name, 0) + result.votes
        official_name, address = PLACE_DETAILS.get(
            key,
            (display_names[key], ""),
        )
        colleges[key] = CollegeResult(
            name=display_names[key],
            canonical_name=key,
            official_name=official_name,
            address=address,
            mesa_count=len(mesas),
            censused_mesa_count=sum(mesa.census is not None for mesa in mesas),
            census=sum(mesa.census or 0 for mesa in mesas),
            voters=sum(mesa.voters for mesa in mesas),
            registered_voters=sum(
                mesa.voters for mesa in mesas if mesa.census is not None
            ),
            abstentions=sum(mesa.abstentions or 0 for mesa in mesas),
            valid_votes=sum(mesa.valid_votes for mesa in mesas),
            candidate_votes=sum(mesa.candidate_votes for mesa in mesas),
            blank_votes=sum(mesa.blank_votes for mesa in mesas),
            null_votes=sum(mesa.null_votes for mesa in mesas),
            parties=parties,
        )
    return colleges


def _summary_rows(
    records: dict[str, dict[str, CollegeResult]],
) -> list[list[object]]:
    rows: list[list[object]] = []
    for spec in ELECTIONS:
        for key in sorted(records[spec.key]):
            result = records[spec.key][key]
            rows.append(
                [
                    spec.label,
                    result.name,
                    key,
                    result.official_name,
                    result.address,
                    result.mesa_count,
                    result.censused_mesa_count,
                    result.census,
                    result.voters,
                    result.registered_voters,
                    _ratio(result.registered_voters, result.census),
                    result.abstentions,
                    _ratio(result.abstentions, result.census),
                    result.valid_votes,
                    result.candidate_votes,
                    result.blank_votes,
                    _ratio(result.blank_votes, result.valid_votes),
                    result.null_votes,
                    _ratio(result.null_votes, result.voters),
                ]
            )
    return rows


def _party_rows(
    records: dict[str, dict[str, CollegeResult]],
) -> list[list[object]]:
    rows: list[list[object]] = []
    for spec in ELECTIONS:
        for key in sorted(records[spec.key]):
            result = records[spec.key][key]
            for party in sorted(
                result.parties,
                key=lambda name: (-result.parties[name], name),
            ):
                votes = result.parties[party]
                rows.append(
                    [
                        spec.label,
                        result.name,
                        key,
                        result.official_name,
                        result.address,
                        party,
                        votes,
                        _ratio(votes, result.valid_votes),
                    ]
                )
    return rows


def _mesa_rows(
    records: dict[str, list[MesaResult]],
) -> list[list[object]]:
    rows: list[list[object]] = []
    for spec in ELECTIONS:
        for mesa in sorted(
            records[spec.key],
            key=lambda item: (_canonical_place(item.polling_place), item.district, item.section, item.mesa),
        ):
            canonical = _canonical_place(mesa.polling_place)
            official_name, address = PLACE_DETAILS.get(
                canonical,
                (mesa.polling_place, ""),
            )
            rows.append(
                [
                    spec.label,
                    mesa.polling_place,
                    canonical,
                    official_name,
                    address,
                    f"{mesa.district}-{mesa.section}-{mesa.mesa}",
                    mesa.district,
                    mesa.section,
                    mesa.mesa,
                    mesa.census,
                    mesa.voters,
                    _ratio(mesa.voters, mesa.census),
                    mesa.abstentions,
                    mesa.valid_votes,
                    mesa.blank_votes,
                    mesa.null_votes,
                ]
            )
    return rows


def _college_info_rows(
    mesas_2026: Sequence[MesaResult],
    colleges_2026: dict[str, CollegeResult],
) -> list[list[object]]:
    rows: list[list[object]] = []
    for key in sorted(colleges_2026):
        result = colleges_2026[key]
        college_mesas = [
            mesa for mesa in mesas_2026
            if _canonical_place(mesa.polling_place) == key
        ]
        sections = sorted({
            f"{mesa.district}-{mesa.section}"
            for mesa in college_mesas
        })
        rows.append(
            [
                result.official_name,
                key,
                result.address,
                len(college_mesas),
                len(sections),
                ", ".join(sections),
                result.census,
                result.voters,
                _ratio(result.registered_voters, result.census),
            ]
        )
    return rows


def _general_change_rows(
    records: dict[str, dict[str, CollegeResult]],
) -> tuple[list[str], list[list[object]]]:
    earlier = records["generales_2023"]
    later = records["generales_2026"]
    if earlier.keys() != later.keys():
        missing_2026 = sorted(earlier.keys() - later.keys())
        missing_2023 = sorted(later.keys() - earlier.keys())
        raise ValueError(
            "Los colegios de las elecciones generales no coinciden. "
            f"Faltan en 2026: {missing_2026}; faltan en 2023: {missing_2023}."
        )

    headers = [
        "Colegio electoral",
        "Clave normalizada",
        "Domicilio",
        "Mesas 2023",
        "Mesas 2026",
        "Mesas con censo 2023",
        "Mesas con censo 2026",
        "Censo 2023",
        "Censo 2026",
        "Diferencia censo",
        "Votantes 2023",
        "Votantes 2026",
        "Diferencia votantes",
        "Participación 2023",
        "Participación 2026",
        "Cambio participación (p.p.)",
        "Votos válidos 2023",
        "Votos válidos 2026",
        "Diferencia votos válidos",
        "Votos en blanco 2023",
        "Votos en blanco 2026",
        "Votos nulos 2023",
        "Votos nulos 2026",
    ]
    common_parties = [
        party
        for party in COMMON_PARTIES
        if party in earlier[next(iter(earlier))].parties
        and party in later[next(iter(later))].parties
    ]
    for party in common_parties:
        headers.extend(
            (
                f"{party} votos 2023",
                f"{party} votos 2026",
                f"Diferencia {party} votos",
                f"{party} % válidos 2023",
                f"{party} % válidos 2026",
                f"Cambio {party} (p.p.)",
            )
        )

    rows: list[list[object]] = []
    for key in sorted(earlier):
        first = earlier[key]
        second = later[key]
        participation_2023 = _ratio(first.registered_voters, first.census)
        participation_2026 = _ratio(second.registered_voters, second.census)
        row: list[object] = [
            first.official_name,
            key,
            first.address,
            first.mesa_count,
            second.mesa_count,
            first.censused_mesa_count,
            second.censused_mesa_count,
            first.census,
            second.census,
            second.census - first.census,
            first.voters,
            second.voters,
            second.voters - first.voters,
            participation_2023,
            participation_2026,
            (participation_2026 - participation_2023) * 100
            if participation_2023 is not None and participation_2026 is not None
            else None,
            first.valid_votes,
            second.valid_votes,
            second.valid_votes - first.valid_votes,
            first.blank_votes,
            second.blank_votes,
            first.null_votes,
            second.null_votes,
        ]
        for party in common_parties:
            first_votes = first.parties.get(party, 0)
            second_votes = second.parties.get(party, 0)
            first_share = _ratio(first_votes, first.valid_votes)
            second_share = _ratio(second_votes, second.valid_votes)
            row.extend(
                (
                    first_votes,
                    second_votes,
                    second_votes - first_votes,
                    first_share,
                    second_share,
                    (second_share - first_share) * 100
                    if first_share is not None and second_share is not None
                    else None,
                )
            )
        rows.append(row)
    return headers, rows


def generate_report(data_dir: Path, output_path: Path) -> Path:
    """Genera un libro Excel con los resultados completos por colegio electoral."""
    mesa_results = {
        spec.key: _read_election(data_dir, spec)
        for spec in ELECTIONS
    }
    records = {
        key: _aggregate_colleges(results)
        for key, results in mesa_results.items()
    }

    expected_colleges = set(records["generales_2023"])
    for spec in ELECTIONS[1:]:
        college_keys = set(records[spec.key])
        if college_keys != expected_colleges:
            missing = sorted(expected_colleges - college_keys)
            extra = sorted(college_keys - expected_colleges)
            raise ValueError(
                f"Los colegios de «{spec.label}» no coinciden con Generales 2023. "
                f"Faltan: {missing}; adicionales: {extra}."
            )

    workbook = Workbook()
    active_sheet = workbook.active
    if active_sheet is not None:
        workbook.remove(active_sheet)
    workbook.properties.title = "Comparativa electoral por colegios - Puertollano"
    workbook.properties.subject = "Resultados agregados por colegio electoral completo"

    summary_headers = [
        "Elección",
        "Colegio electoral",
        "Clave normalizada",
        "Nombre oficial",
        "Domicilio",
        "Mesas",
        "Mesas con censo",
        "Censo",
        "Votantes",
        "Votantes con censo",
        "Participación",
        "Abstenciones",
        "Abstención",
        "Votos válidos",
        "Votos a candidaturas",
        "Votos en blanco",
        "% en blanco sobre válidos",
        "Votos nulos",
        "% nulos sobre votantes",
    ]
    _append_table(
        workbook,
        "Resumen colegios",
        summary_headers,
        _summary_rows(records),
        percentage_headers={
            "Participación",
            "Abstención",
            "% en blanco sobre válidos",
            "% nulos sobre votantes",
        },
    )

    _append_table(
        workbook,
        "Información colegios",
        [
            "Colegio electoral",
            "Clave normalizada",
            "Domicilio",
            "Mesas 2026",
            "Secciones 2026",
            "Secciones habilitadas",
            "Censo 2026",
            "Votantes 2026",
            "Participación 2026",
        ],
        _college_info_rows(
            mesa_results["generales_2026"],
            records["generales_2026"],
        ),
        percentage_headers={"Participación 2026"},
    )

    party_headers = [
        "Elección",
        "Colegio electoral",
        "Clave normalizada",
        "Nombre oficial",
        "Domicilio",
        "Candidatura",
        "Votos",
        "% de votos válidos",
    ]
    _append_table(
        workbook,
        "Candidaturas colegio",
        party_headers,
        _party_rows(records),
        percentage_headers={"% de votos válidos"},
    )

    mesa_headers = [
        "Elección",
        "Lugar electoral",
        "Clave normalizada",
        "Nombre oficial",
        "Domicilio",
        "Mesa",
        "Distrito",
        "Sección",
        "Código mesa",
        "Censo",
        "Votantes",
        "Participación",
        "Abstenciones",
        "Votos válidos",
        "Votos en blanco",
        "Votos nulos",
    ]
    _append_table(
        workbook,
        "Mesas por colegio",
        mesa_headers,
        _mesa_rows(mesa_results),
        percentage_headers={"Participación"},
    )

    change_headers, change_rows = _general_change_rows(records)
    percentage_headers = {
        "Participación 2023",
        "Participación 2026",
    }
    percentage_headers.update(
        header for header in change_headers if "% válidos" in header
    )
    point_headers = {
        header for header in change_headers if "(p.p.)" in header
    }
    _append_table(
        workbook,
        "Cambio Generales",
        change_headers,
        change_rows,
        percentage_headers=percentage_headers,
        point_headers=point_headers,
    )

    _append_table(
        workbook,
        "Criterios",
        ["Concepto", "Criterio"],
        [
            [
                "Colegio completo",
                "Agrupa todas las mesas asociadas al mismo lugar electoral.",
            ],
            [
                "Participación",
                "Suma los votantes y el censo de las mesas con censo; las mesas "
                "sin censo no forman parte del denominador.",
            ],
            [
                "Clave normalizada",
                "Normaliza tildes, puntuación y cambios conocidos de denominación "
                "para comparar el mismo colegio en las tres elecciones.",
            ],
            [
                "Domicilios",
                "Los domicilios incorporados corresponden al listado municipal "
                "facilitado para los 21 locales electorales de las Generales 2026.",
            ],
            [
                "Generales 2026",
                "Los libros constatan 66 mesas repartidas en 36 secciones y "
                "21 colegios electorales normalizados.",
            ],
            [
                "Cambio Generales",
                "Compara Generales 2023 con Generales 2026. Las municipales se "
                "muestran en los resúmenes, pero no participan en el cambio.",
            ],
        ],
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    return output_path


def main(argv: Sequence[str] | None = None) -> None:
    project_root = Path(__file__).resolve().parents[2]
    parser = argparse.ArgumentParser(
        description="Compara los resultados electorales de Puertollano por colegio completo."
    )
    parser.add_argument(
        "--datos",
        type=Path,
        default=project_root / "Datos",
        help="Carpeta con los tres archivos XLSM (por defecto: ./Datos).",
    )
    parser.add_argument(
        "--salida",
        type=Path,
        default=project_root / "comparativa_colegios.xlsx",
        help="Ruta del informe Excel generado.",
    )
    args = parser.parse_args(argv)
    output_path = generate_report(args.datos, args.salida)
    print(f"Informe comparativo por colegios creado: {output_path}")


if __name__ == "__main__":
    main()