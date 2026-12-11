"""Compara los resultados electorales de Puertollano por distrito."""

from __future__ import annotations

import argparse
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
    from comparativa_mesas import (
        COMMON_PARTIES,
        ELECTIONS,
        MesaResult,
        _append_table,
        _ratio,
        _read_election,
    )


@dataclass(frozen=True)
class DistrictResult:
    district: str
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


def _aggregate_districts(
    results: Sequence[MesaResult],
) -> dict[str, DistrictResult]:
    grouped: dict[str, list[MesaResult]] = {}
    for result in results:
        grouped.setdefault(result.district, []).append(result)

    districts: dict[str, DistrictResult] = {}
    for district, mesas in grouped.items():
        parties: dict[str, int] = {}
        for mesa in mesas:
            for name, result in mesa.parties.items():
                parties[name] = parties.get(name, 0) + result.votes
        districts[district] = DistrictResult(
            district=district,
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
    return districts


def _summary_rows(
    records: dict[str, dict[str, DistrictResult]],
) -> list[list[object]]:
    rows: list[list[object]] = []
    for spec in ELECTIONS:
        for district in sorted(records[spec.key]):
            result = records[spec.key][district]
            rows.append(
                [
                    spec.label,
                    district,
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
    records: dict[str, dict[str, DistrictResult]],
) -> list[list[object]]:
    rows: list[list[object]] = []
    for spec in ELECTIONS:
        for district in sorted(records[spec.key]):
            result = records[spec.key][district]
            for party, votes in result.parties.items():
                rows.append(
                    [
                        spec.label,
                        district,
                        party,
                        votes,
                        _ratio(votes, result.valid_votes),
                    ]
                )
    return rows


def _general_change_rows(
    records: dict[str, dict[str, DistrictResult]],
) -> tuple[list[str], list[list[object]]]:
    earlier = records["generales_2023"]
    later = records["generales_2026"]
    if earlier.keys() != later.keys():
        missing_2026 = sorted(earlier.keys() - later.keys())
        missing_2023 = sorted(later.keys() - earlier.keys())
        raise ValueError(
            "Los distritos de las elecciones generales no coinciden. "
            f"Faltan en 2026: {missing_2026}; faltan en 2023: {missing_2023}."
        )

    headers = [
        "Distrito (DIS)",
        "Mesas 2023",
        "Mesas 2026",
        "Mesas con censo 2023",
        "Mesas con censo 2026",
        "Censo 2023",
        "Censo 2026",
        "Diferencia censo",
        "Votantes 2023",
        "Votantes 2026",
        "Votantes con censo 2023",
        "Votantes con censo 2026",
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
    for district in sorted(earlier):
        first = earlier[district]
        second = later[district]
        participation_2023 = _ratio(first.registered_voters, first.census)
        participation_2026 = _ratio(second.registered_voters, second.census)
        row: list[object] = [
            district,
            first.mesa_count,
            second.mesa_count,
            first.censused_mesa_count,
            second.censused_mesa_count,
            first.census,
            second.census,
            second.census - first.census,
            first.voters,
            second.voters,
            first.registered_voters,
            second.registered_voters,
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
            first_votes = first.parties[party]
            second_votes = second.parties[party]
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
    """Genera un libro Excel con resumen electoral agrupado por distrito."""
    mesa_results = {
        spec.key: _read_election(data_dir, spec)
        for spec in ELECTIONS
    }
    records = {
        key: _aggregate_districts(results)
        for key, results in mesa_results.items()
    }
    expected_districts = set(records[ELECTIONS[0].key])
    for spec in ELECTIONS[1:]:
        district_codes = set(records[spec.key])
        if district_codes != expected_districts:
            missing = sorted(expected_districts - district_codes)
            extra = sorted(district_codes - expected_districts)
            raise ValueError(
                f"Los distritos de «{spec.label}» no coinciden con Generales 2023. "
                f"Faltan: {missing}; adicionales: {extra}."
            )

    workbook = Workbook()
    active_sheet = workbook.active
    if active_sheet is not None:
        workbook.remove(active_sheet)
    workbook.properties.title = "Comparativa electoral por distritos - Puertollano"
    workbook.properties.subject = "Resultados por distrito (código DIS)"

    summary_headers = [
        "Elección",
        "Distrito (DIS)",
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
        "Resumen distritos",
        summary_headers,
        _summary_rows(records),
        percentage_headers={
            "Participación",
            "Abstención",
            "% en blanco sobre válidos",
            "% nulos sobre votantes",
        },
    )

    party_headers = [
        "Elección",
        "Distrito (DIS)",
        "Candidatura",
        "Votos",
        "% de votos válidos",
    ]
    _append_table(
        workbook,
        "Candidaturas distrito",
        party_headers,
        _party_rows(records),
        percentage_headers={"% de votos válidos"},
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

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    return output_path


def main(argv: Sequence[str] | None = None) -> None:
    project_root = Path(__file__).resolve().parents[2]
    parser = argparse.ArgumentParser(
        description="Compara los resultados electorales de Puertollano por distrito."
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
        default=project_root / "comparativa_distritos.xlsx",
        help="Ruta del informe Excel generado.",
    )
    args = parser.parse_args(argv)
    output_path = generate_report(args.datos, args.salida)
    print(f"Informe comparativo creado: {output_path}")


if __name__ == "__main__":
    main()