"""Compara los resultados electorales de Puertollano por barriada."""

from __future__ import annotations

import argparse
import sys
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


@dataclass(frozen=True)
class BarrioCatalogEntry:
    name: str
    college_numbers: tuple[int, ...]
    college_names: tuple[str, ...]
    mesa_codes: tuple[str, ...]
    status: str
    field_estimate: str
    lean: str
    source: str


@dataclass(frozen=True)
class BarrioResult:
    name: str
    mesa_count: int
    censused_mesa_count: int
    census: int
    voters: int
    registered_voters: int
    abstentions: int
    valid_votes: int
    blank_votes: int
    null_votes: int
    parties: dict[str, int]


BARRIADAS = (
    BarrioCatalogEntry(
        "Fraternidad",
        (9, 14, 15, 16),
        (
            "I.E.S. Leonardo Da Vinci",
            "C.P. Ángel Andrade",
            "C.P. Vicente Aleixandre",
            "C.P. Miguel de Unamuno",
        ),
        (
            "02-008-U", "02-009-A", "02-009-B",
            "03-009-A", "03-009-B", "03-009-C",
            "03-012-A", "03-012-B",
            "03-013-A", "03-013-B", "03-014-A", "03-014-B",
        ),
        "12 mesas asignadas; colegio 9 en el borde con El Carmen",
        "02-008-U incluye Ciudad Jardín, aprox. 100 votantes no aislables",
        "No se aisla por barrio; 02-008-U queda en el agregado de Fraternidad",
        "Plano municipal",
    ),
    BarrioCatalogEntry(
        "El Carmen",
        (8,),
        ("Colegio Público Cervantes",),
        ("02-004-A", "02-004-B", "02-004-C"),
        "3 mesas asignadas",
        "",
        "",
        "Plano municipal",
    ),
    BarrioCatalogEntry(
        "Centro Sur",
        (1, 2, 6, 7, 13),
        (
            "Colegio Público Gonzalo de Berceo",
            "C.P. D. Jiménez Avendaño – Antiguo P. Manjón",
            "Colegio Público Tierno Galván",
            "I.E.S. Virgen de Gracia – Antigua Escuela de Maestría",
            "C.P. Giner de los Ríos",
        ),
        (
            "01-001-A", "01-001-B", "04-001-U",
            "01-002-A", "01-002-B", "01-002-C", "01-004-U",
            "02-001-A", "02-001-B", "02-001-C", "02-002-A", "02-002-B",
            "02-010-A", "02-010-B",
            "02-003-A", "02-003-B", "03-007-U",
            "03-006-A", "03-006-B", "03-008-A", "03-008-B",
        ),
        "21 mesas asignadas",
        "",
        "",
        "Plano municipal",
    ),
    BarrioCatalogEntry(
        "Santa Ana",
        (10, 11),
        (
            "Colegio Público Ramón y Cajal",
            "Colegio San Juan Bosco – Salesianos",
        ),
        (
            "03-001-A", "03-001-B", "03-002-A", "03-002-B", "03-002-C",
            "03-003-A", "03-003-B", "03-004-A", "03-004-B",
        ),
        "9 mesas asignadas",
        "",
        "",
        "Plano municipal",
    ),
    BarrioCatalogEntry(
        "Las Mercedes",
        (5, 21),
        (
            "Centro Social Polivalente Las Mercedes",
            "Colegio Público Doctor Limón",
        ),
        ("01-007-U", "05-001-U"),
        "2 mesas asignadas; colegio 5 con confianza baja en el límite con Centro Sur",
        "",
        "",
        "Plano municipal",
    ),
    BarrioCatalogEntry(
        "Libertad",
        (3, 17, 18),
        (
            "Colegio Público Juan Ramón Jiménez",
            "Colegio Santa Bárbara",
            "Colegio Público Calderón de la Barca",
        ),
        (
            "04-004-A", "04-004-B",
            "04-003-U", "04-005-A", "04-005-B", "04-006-A", "04-006-B",
            "04-007-A", "04-007-B", "04-011-A", "04-011-B",
        ),
        "11 mesas asignadas",
        "01-003-U se asigna a Cañamares y no a Libertad",
        "",
        "Plano municipal",
    ),
    BarrioCatalogEntry(
        "Cañamares",
        (3, 4),
        (
            "Colegio Público Juan Ramón Jiménez",
            "C.P. Mireia Belmonte – Antiguo Menéndez Pelayo",
        ),
        ("01-003-U", "01-005-A", "01-005-B"),
        "3 mesas; confianza baja en ambas asignaciones",
        "01-003-U anotada junto a Cañamares; colegio 4 marcado como posible",
        "",
        "Plano municipal",
    ),
    BarrioCatalogEntry(
        "Constitución",
        (19,),
        ("Anexo C.P. Calderón de la Barca",),
        ("04-008-U", "04-009-U"),
        "2 mesas asignadas",
        "",
        "",
        "Plano municipal",
    ),
    BarrioCatalogEntry(
        "El Poblado",
        (12, 20),
        (
            "Colegio Inmaculada – Repsol",
            "I.E.S. Galileo Galilei",
        ),
        ("03-005-A", "03-005-B", "04-010-U"),
        "3 mesas asignadas",
        "04-010-U incluye El Villar, aprox. 100 vecinos no aislables",
        "No se aisla por barrio; 04-010-U queda en el agregado de El Poblado",
        "Plano municipal",
    ),
    BarrioCatalogEntry(
        "El Villar",
        (20,),
        ("I.E.S. Galileo Galilei",),
        (),
        "Sin mesa propia; referencia territorial dentro de 04-010-U",
        "133 habitantes empadronados; aprox. 100 vecinos",
        "Inclinación aproximada hacia PSOE: 75 %",
        "Plano municipal, Fase 0 e INE/TodoPueblos citado",
    ),
    BarrioCatalogEntry(
        "Ciudad Jardín",
        (9,),
        ("I.E.S. Leonardo Da Vinci",),
        (),
        "Sin mesa propia; referencia territorial dentro de 02-008-U",
        "Aprox. 100 votantes",
        "Inclinación mayoritaria hacia PP",
        "Plano municipal y Fase 0",
    ),
)

PRIMARY_BARRIADAS = BARRIADAS[:-2]


def _mesa_code(result: MesaResult) -> str:
    return f"{result.district}-{result.section}-{result.mesa}"


def _aggregate_barrios(
    results: Sequence[MesaResult],
) -> dict[str, BarrioResult]:
    by_code = {_mesa_code(result): result for result in results}
    records: dict[str, BarrioResult] = {}
    for entry in BARRIADAS:
        mesas = [by_code[code] for code in entry.mesa_codes if code in by_code]
        parties: dict[str, int] = {}
        for mesa in mesas:
            for party, result in mesa.parties.items():
                parties[party] = parties.get(party, 0) + result.votes
        records[entry.name] = BarrioResult(
            name=entry.name,
            mesa_count=len(mesas),
            censused_mesa_count=sum(mesa.census is not None for mesa in mesas),
            census=sum(mesa.census or 0 for mesa in mesas),
            voters=sum(mesa.voters for mesa in mesas),
            registered_voters=sum(
                mesa.voters for mesa in mesas if mesa.census is not None
            ),
            abstentions=sum(mesa.abstentions or 0 for mesa in mesas),
            valid_votes=sum(mesa.valid_votes for mesa in mesas),
            blank_votes=sum(mesa.blank_votes for mesa in mesas),
            null_votes=sum(mesa.null_votes for mesa in mesas),
            parties=parties,
        )
    return records


def _summary_rows(
    records: dict[str, dict[str, BarrioResult]],
) -> list[list[object]]:
    rows: list[list[object]] = []
    for spec in ELECTIONS:
        for entry in PRIMARY_BARRIADAS:
            result = records[spec.key][entry.name]
            rows.append(
                [
                    spec.label,
                    entry.name,
                    ", ".join(entry.mesa_codes),
                    ", ".join(entry.college_names),
                    ", ".join(str(number) for number in entry.college_numbers),
                    entry.status,
                    result.mesa_count,
                    result.censused_mesa_count,
                    result.census,
                    result.voters,
                    result.registered_voters,
                    _ratio(result.registered_voters, result.census),
                    result.valid_votes,
                    result.blank_votes,
                    _ratio(result.blank_votes, result.valid_votes),
                    result.null_votes,
                    _ratio(result.null_votes, result.voters),
                ]
            )
    return rows


def _party_rows(
    records: dict[str, dict[str, BarrioResult]],
) -> list[list[object]]:
    rows: list[list[object]] = []
    for spec in ELECTIONS:
        for entry in PRIMARY_BARRIADAS:
            result = records[spec.key][entry.name]
            if not result.mesa_count:
                continue
            for party in sorted(
                result.parties,
                key=lambda name: (-result.parties[name], name),
            ):
                votes = result.parties[party]
                rows.append(
                    [
                        spec.label,
                        entry.name,
                        ", ".join(entry.mesa_codes),
                        party,
                        votes,
                        _ratio(votes, result.valid_votes),
                    ]
                )
    return rows


def _general_change_rows(
    records: dict[str, dict[str, BarrioResult]],
) -> tuple[list[str], list[list[object]]]:
    earlier = records["generales_2023"]
    later = records["generales_2026"]
    headers = [
        "Barriada",
        "Mesas utilizadas",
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
    ]
    common_parties = [
        party
        for party in COMMON_PARTIES
        if any(party in result.parties for result in earlier.values())
        and any(party in result.parties for result in later.values())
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
    for entry in PRIMARY_BARRIADAS:
        first = earlier[entry.name]
        second = later[entry.name]
        participation_2023 = _ratio(first.registered_voters, first.census)
        participation_2026 = _ratio(second.registered_voters, second.census)
        row: list[object] = [
            entry.name,
            ", ".join(entry.mesa_codes),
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


def _validate_barriada_coverage(
    mesa_results: dict[str, list[MesaResult]],
) -> None:
    assigned: dict[str, str] = {}
    duplicates: dict[str, list[str]] = {}
    for entry in PRIMARY_BARRIADAS:
        for code in entry.mesa_codes:
            if code in assigned:
                duplicates.setdefault(code, [assigned[code]]).append(entry.name)
            else:
                assigned[code] = entry.name

    if duplicates:
        details = ", ".join(
            f"{code} -> {' / '.join(names)}"
            for code, names in sorted(duplicates.items())
        )
        raise ValueError(f"Mesas asignadas a más de una barriada: {details}.")
    if len(assigned) != 66:
        raise ValueError(
            f"El catálogo asigna {len(assigned)} mesas; se esperaban 66."
        )

    for spec in ELECTIONS:
        source_codes = {
            _mesa_code(result)
            for result in mesa_results[spec.key]
        }
        missing = sorted(set(assigned) - source_codes)
        extra = sorted(source_codes - set(assigned))
        if missing or extra:
            raise ValueError(
                f"Las mesas del catálogo no coinciden con «{spec.label}». "
                f"Faltan: {missing}; adicionales: {extra}."
            )


def _mesa_detail_rows(
    records: dict[str, list[MesaResult]],
) -> list[list[object]]:
    mesa_to_barriadas: dict[str, list[str]] = {}
    for entry in BARRIADAS:
        for code in entry.mesa_codes:
            mesa_to_barriadas.setdefault(code, []).append(entry.name)

    rows: list[list[object]] = []
    for spec in ELECTIONS:
        for result in sorted(
            records[spec.key],
            key=lambda mesa: (
                mesa.district,
                mesa.section,
                mesa.mesa,
            ),
        ):
            code = _mesa_code(result)
            if code not in mesa_to_barriadas:
                continue
            rows.append(
                [
                    spec.label,
                    code,
                    ", ".join(mesa_to_barriadas[code]),
                    result.polling_place,
                    result.district,
                    result.section,
                    result.mesa,
                    result.census,
                    result.voters,
                    _ratio(result.voters, result.census),
                    result.valid_votes,
                    result.blank_votes,
                    result.null_votes,
                ]
            )
    return rows


def generate_report(data_dir: Path, output_path: Path) -> Path:
    """Genera el informe de comparación electoral por barriadas."""
    mesa_results = {
        spec.key: _read_election(data_dir, spec)
        for spec in ELECTIONS
    }
    _validate_barriada_coverage(mesa_results)
    records = {
        key: _aggregate_barrios(results)
        for key, results in mesa_results.items()
    }

    workbook = Workbook()
    active_sheet = workbook.active
    if active_sheet is not None:
        workbook.remove(active_sheet)
    workbook.properties.title = "Comparativa electoral por barriadas - Puertollano"
    workbook.properties.subject = "Comparativa territorial por barriadas y mesas verificadas"

    summary_headers = [
        "Elección",
        "Barriada",
        "Mesas utilizadas",
        "Colegios asociados",
        "Números de colegio",
        "Estado territorial",
        "Mesas",
        "Mesas con censo",
        "Censo",
        "Votantes",
        "Votantes con censo",
        "Participación",
        "Votos válidos",
        "Votos en blanco",
        "% en blanco sobre válidos",
        "Votos nulos",
        "% nulos sobre votantes",
    ]
    _append_table(
        workbook,
        "Resumen barrios",
        summary_headers,
        _summary_rows(records),
        percentage_headers={
            "Participación",
            "% en blanco sobre válidos",
            "% nulos sobre votantes",
        },
    )

    _append_table(
        workbook,
        "Candidaturas barrio",
        [
            "Elección",
            "Barriada",
            "Mesas utilizadas",
            "Candidatura",
            "Votos",
            "% de votos válidos",
        ],
        _party_rows(records),
        percentage_headers={"% de votos válidos"},
    )

    _append_table(
        workbook,
        "Mesas por barriada",
        [
            "Elección",
            "Mesa",
            "Barriada",
            "Lugar electoral",
            "Distrito",
            "Sección",
            "Código mesa",
            "Censo",
            "Votantes",
            "Participación",
            "Votos válidos",
            "Votos en blanco",
            "Votos nulos",
        ],
        _mesa_detail_rows(mesa_results),
        percentage_headers={"Participación"},
    )

    change_headers, change_rows = _general_change_rows(records)
    _append_table(
        workbook,
        "Cambio Generales",
        change_headers,
        change_rows,
        percentage_headers={
            "Participación 2023",
            "Participación 2026",
            *(
                header
                for header in change_headers
                if "% válidos" in header
            ),
        },
        point_headers={
            header for header in change_headers if "(p.p.)" in header
        },
    )

    catalog_rows = []
    for entry in BARRIADAS:
        catalog_rows.append(
            [
                entry.name,
                ", ".join(str(number) for number in entry.college_numbers),
                ", ".join(entry.college_names),
                ", ".join(entry.mesa_codes),
                entry.status,
                entry.field_estimate,
                entry.lean,
                entry.source,
            ]
        )
    _append_table(
        workbook,
        "Barriadas",
        [
            "Barriada",
            "Números de colegio",
            "Colegios asociados",
            "Códigos de mesa",
            "Estado territorial",
            "Estimación de campo",
            "Inclinación indicada",
            "Fuente",
        ],
        catalog_rows,
    )

    _append_table(
        workbook,
        "Criterios",
        ["Concepto", "Criterio"],
        [
            [
                "Unidad territorial",
                "La comparativa usa exactamente los códigos de mesa "
                "(dis-sección-mesa), no nombres abreviados.",
            ],
            [
                "Mesas compartidas",
                "Una mesa puede incluir electores de varias barriadas. "
                "No se atribuyen votos individuales a un barrio.",
            ],
            [
                "Cobertura completa",
                "Las nueve barriadas principales contienen las 66 mesas. "
                "Cada mesa aparece una sola vez.",
            ],
            [
                "Referencias sin mesa propia",
                "Ciudad Jardín se incluye dentro de 02-008-U en Fraternidad "
                "y El Villar dentro de 04-010-U en El Poblado.",
            ],
            [
                "Estimaciones",
                "Las cifras de campo de Ciudad Jardín y El Villar son "
                "estimaciones territoriales y no resultados oficiales del barrio.",
            ],
        ],
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    return output_path


def main(argv: Sequence[str] | None = None) -> None:
    project_root = Path(__file__).resolve().parents[2]
    parser = argparse.ArgumentParser(
        description="Compara los resultados electorales por barriada."
    )
    parser.add_argument(
        "--datos",
        type=Path,
        default=project_root / "Datos",
        help="Carpeta con los tres archivos XLSM.",
    )
    parser.add_argument(
        "--salida",
        type=Path,
        default=project_root / "comparativa_por_barrios.xlsx",
        help="Ruta del informe Excel generado.",
    )
    args = parser.parse_args(argv)
    output_path = generate_report(args.datos, args.salida)
    print(f"Informe comparativo por barriadas creado: {output_path}")


if __name__ == "__main__":
    main()