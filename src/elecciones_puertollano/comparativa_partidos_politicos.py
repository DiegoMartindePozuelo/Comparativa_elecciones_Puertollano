"""Compara los resultados de candidaturas entre elecciones y mesas."""

from __future__ import annotations

import argparse
from dataclasses import dataclass
from pathlib import Path
from typing import Sequence

from openpyxl import Workbook

if __package__:
    from .comparativa_mesas import (
        ELECTIONS,
        ElectionSpec,
        MesaResult,
        _append_table,
        _ratio,
        _read_election,
    )
else:
    from comparativa_mesas import (
        ELECTIONS,
        ElectionSpec,
        MesaResult,
        _append_table,
        _ratio,
        _read_election,
    )

REPORT_ELECTION_KEYS = (
    "municipales_2023",
    "generales_2023",
    "generales_2026",
)


@dataclass(frozen=True)
class ElectionTotals:
    spec: ElectionSpec
    mesa_count: int
    total_valid_votes: int
    total_blank_votes: int
    party_votes: dict[str, int]
    party_ranks: dict[str, int]


def _election_totals(
    spec: ElectionSpec,
    mesas: Sequence[MesaResult],
) -> ElectionTotals:
    party_votes: dict[str, int] = {}
    for mesa in mesas:
        for party, result in mesa.parties.items():
            party_votes[party] = party_votes.get(party, 0) + result.votes
    ranked_parties = sorted(
        party_votes,
        key=lambda party: (-party_votes[party], party),
    )
    return ElectionTotals(
        spec=spec,
        mesa_count=len(mesas),
        total_valid_votes=sum(mesa.valid_votes for mesa in mesas),
        total_blank_votes=sum(mesa.blank_votes for mesa in mesas),
        party_votes=party_votes,
        party_ranks={
            party: rank for rank, party in enumerate(ranked_parties, start=1)
        },
    )


def _summary_rows(
    totals: dict[str, ElectionTotals],
) -> list[list[object]]:
    rows: list[list[object]] = []
    for key in REPORT_ELECTION_KEYS:
        election = totals[key]
        parties = sorted(
            election.party_votes,
            key=lambda party: (-election.party_votes[party], party),
        )
        for party in parties:
            votes = election.party_votes[party]
            rows.append(
                [
                    election.spec.label,
                    election.spec.date,
                    election.mesa_count,
                    election.party_ranks[party],
                    party,
                    votes,
                    _ratio(votes, election.total_valid_votes),
                    election.total_valid_votes,
                    election.total_blank_votes,
                ]
            )
    return rows


def _general_change_rows(
    totals: dict[str, ElectionTotals],
) -> list[list[object]]:
    earlier = totals["generales_2023"]
    later = totals["generales_2026"]
    all_parties = sorted(set(earlier.party_votes) | set(later.party_votes))
    rows: list[list[object]] = []
    for party in all_parties:
        votes_2023 = earlier.party_votes.get(party, 0)
        votes_2026 = later.party_votes.get(party, 0)
        share_2023 = _ratio(votes_2023, earlier.total_valid_votes)
        share_2026 = _ratio(votes_2026, later.total_valid_votes)
        rows.append(
            [
                party,
                party in earlier.party_votes,
                party in later.party_votes,
                earlier.party_ranks.get(party),
                later.party_ranks.get(party),
                votes_2023,
                votes_2026,
                votes_2026 - votes_2023,
                share_2023,
                share_2026,
                (share_2026 - share_2023) * 100
                if share_2023 is not None and share_2026 is not None
                else None,
            ]
        )
    def sort_key(row: list[object]) -> tuple[bool, float, str]:
        change_points = row[10]
        if isinstance(change_points, (int, float)):
            return False, -float(change_points), str(row[0])
        return True, 0.0, str(row[0])

    rows.sort(key=sort_key)
    return rows


def _mesa_detail_rows(
    records: dict[str, list[MesaResult]],
    specs: dict[str, ElectionSpec],
) -> list[list[object]]:
    rows: list[list[object]] = []
    for key in REPORT_ELECTION_KEYS:
        spec = specs[key]
        for mesa in sorted(
            records[key],
            key=lambda result: (result.district, result.section, result.mesa),
        ):
            ranked_parties = sorted(
                mesa.parties,
                key=lambda party: (-mesa.parties[party].votes, party),
            )
            party_ranks = {
                party: rank for rank, party in enumerate(ranked_parties, start=1)
            }
            for party in ranked_parties:
                votes = mesa.parties[party].votes
                rows.append(
                    [
                        spec.label,
                        spec.date,
                        f"{mesa.district}-{mesa.section}-{mesa.mesa}",
                        mesa.district,
                        mesa.section,
                        mesa.mesa,
                        mesa.polling_place,
                        party_ranks[party],
                        party,
                        votes,
                        _ratio(votes, mesa.valid_votes),
                        mesa.valid_votes,
                        mesa.census,
                    ]
                )
    return rows


def generate_report(data_dir: Path, output_path: Path) -> Path:
    """Genera resultados por candidatura y una comparación de las generales."""
    specs = {spec.key: spec for spec in ELECTIONS}
    records = {
        key: _read_election(data_dir, specs[key])
        for key in REPORT_ELECTION_KEYS
    }
    totals = {
        key: _election_totals(specs[key], records[key])
        for key in REPORT_ELECTION_KEYS
    }

    workbook = Workbook()
    active_sheet = workbook.active
    if active_sheet is not None:
        workbook.remove(active_sheet)
    workbook.properties.title = "Estudio de partidos políticos - Puertollano"
    workbook.properties.subject = (
        "Resultados por candidatura, evolución de Generales y detalle por mesa"
    )

    _append_table(
        workbook,
        "Resumen por candidatura",
        [
            "Elección",
            "Fecha",
            "Mesas",
            "Puesto",
            "Candidatura",
            "Votos",
            "% de votos válidos",
            "Votos válidos totales",
            "Votos en blanco totales",
        ],
        _summary_rows(totals),
        percentage_headers={"% de votos válidos"},
    )
    _append_table(
        workbook,
        "Cambio Generales",
        [
            "Candidatura",
            "Presente en 2023",
            "Presente en 2026",
            "Puesto 2023",
            "Puesto 2026",
            "Votos 2023",
            "Votos 2026",
            "Variación votos",
            "% válidos 2023",
            "% válidos 2026",
            "Variación cuota (p.p.)",
        ],
        _general_change_rows(totals),
        percentage_headers={"% válidos 2023", "% válidos 2026"},
        point_headers={"Variación cuota (p.p.)"},
    )
    _append_table(
        workbook,
        "Partidos por mesa",
        [
            "Elección",
            "Fecha",
            "Mesa",
            "Distrito (DIS)",
            "Sección",
            "Código mesa",
            "Lugar electoral",
            "Puesto en mesa",
            "Candidatura",
            "Votos",
            "% de votos válidos",
            "Votos válidos de la mesa",
            "Censo de la mesa",
        ],
        _mesa_detail_rows(records, specs),
        percentage_headers={"% de votos válidos"},
    )
    _append_table(
        workbook,
        "Criterios",
        ["Concepto", "Criterio"],
        [
            [
                "Resumen por candidatura",
                "Suma los votos de cada candidatura en las 66 mesas y calcula "
                "su cuota sobre los votos válidos totales.",
            ],
            [
                "Puesto",
                "Orden descendente por votos; los empates se resuelven "
                "alfabéticamente para mostrar un orden estable.",
            ],
            [
                "Cambio Generales",
                "Compara únicamente Generales 2023 con Generales 2026. "
                "La cuota es votos de candidatura entre votos válidos.",
            ],
            [
                "Municipales",
                "Se presentan en el resumen y en el detalle por mesa, pero no "
                "se restan de los resultados generales porque son otro tipo de elección.",
            ],
            [
                "Nombres de candidaturas",
                "Se conservan los nombres de los libros fuente. Una candidatura "
                "ausente en una elección figura con cero votos; no se armonizan "
                "coaliciones ni cambios de denominación.",
            ],
        ],
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    return output_path


def main(argv: Sequence[str] | None = None) -> None:
    project_root = Path(__file__).resolve().parents[2]
    parser = argparse.ArgumentParser(
        description="Compara los resultados por partido y mesa en las tres elecciones."
    )
    parser.add_argument(
        "--datos",
        type=Path,
        default=project_root / "Datos",
        help="Carpeta con los libros XLSM (por defecto: ./Datos).",
    )
    parser.add_argument(
        "--salida",
        type=Path,
        default=project_root / "comparativa_partidos_politicos.xlsx",
        help="Ruta del informe Excel generado.",
    )
    args = parser.parse_args(argv)
    output_path = generate_report(args.datos, args.salida)
    print(f"Estudio por partidos creado: {output_path}")


if __name__ == "__main__":
    main()