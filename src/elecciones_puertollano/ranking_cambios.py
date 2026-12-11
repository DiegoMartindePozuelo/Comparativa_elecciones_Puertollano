"""Rankea los mayores cambios de voto por mesa entre dos elecciones generales."""

from __future__ import annotations

import argparse
from dataclasses import dataclass
from pathlib import Path
from typing import Sequence

from openpyxl import Workbook

if __package__:
    from .comparativa_mesas import MesaResult, _append_table, _ratio
    from .indice_volatilidad import _load_results
else:
    from comparativa_mesas import MesaResult, _append_table, _ratio
    from indice_volatilidad import _load_results

RANKED_PARTIES = ("PP", "PSOE", "VOX")


@dataclass(frozen=True)
class MesaPartyChange:
    party: str
    district: str
    section: str
    mesa: str
    polling_place: str
    votes_2023: int
    votes_2026: int
    share_2023: float
    share_2026: float
    change_points: float
    census_2023: int | None
    census_2026: int | None
    turnout_2023: float | None
    turnout_2026: float | None
    valid_votes_2023: int
    valid_votes_2026: int

    @property
    def mesa_code(self) -> str:
        return f"{self.district}-{self.section}-{self.mesa}"

    @property
    def vote_change(self) -> int:
        return self.votes_2026 - self.votes_2023

    @property
    def turnout_change_points(self) -> float | None:
        if self.turnout_2023 is None or self.turnout_2026 is None:
            return None
        return (self.turnout_2026 - self.turnout_2023) * 100


def _share(result: MesaResult, party: str) -> float:
    if result.valid_votes <= 0:
        raise ValueError(
            f"No se puede calcular la cuota en la mesa "
            f"{result.district}-{result.section}-{result.mesa}: "
            "no tiene votos válidos."
        )
    party_result = result.parties.get(party)
    votes = party_result.votes if party_result is not None else 0
    return votes / result.valid_votes


def _mesa_changes(data_dir: Path) -> list[MesaPartyChange]:
    records = _load_results(data_dir)
    earlier = records["generales_2023"]
    later = records["generales_2026"]
    changes: list[MesaPartyChange] = []
    for key in sorted(earlier):
        first = earlier[key]
        second = later[key]
        for party in sorted(set(first.parties) | set(second.parties)):
            first_result = first.parties.get(party)
            second_result = second.parties.get(party)
            first_votes = first_result.votes if first_result is not None else 0
            second_votes = second_result.votes if second_result is not None else 0
            first_share = _share(first, party)
            second_share = _share(second, party)
            changes.append(
                MesaPartyChange(
                    party=party,
                    district=key[0],
                    section=key[1],
                    mesa=key[2],
                    polling_place=second.polling_place,
                    votes_2023=first_votes,
                    votes_2026=second_votes,
                    share_2023=first_share,
                    share_2026=second_share,
                    change_points=(second_share - first_share) * 100,
                    census_2023=first.census,
                    census_2026=second.census,
                    turnout_2023=_ratio(first.voters, first.census),
                    turnout_2026=_ratio(second.voters, second.census),
                    valid_votes_2023=first.valid_votes,
                    valid_votes_2026=second.valid_votes,
                )
            )
    return changes


def _change_row(rank: int, change: MesaPartyChange) -> list[object]:
    return [
        rank,
        change.party,
        change.mesa_code,
        change.polling_place,
        change.votes_2023,
        change.votes_2026,
        change.vote_change,
        change.share_2023,
        change.share_2026,
        change.change_points,
        change.census_2023,
        change.census_2026,
        change.turnout_2023,
        change.turnout_2026,
        change.turnout_change_points,
    ]


def _ranking_rows(
    changes: Sequence[MesaPartyChange],
    parties: Sequence[str],
    *,
    growing: bool,
    limit: int | None,
) -> list[list[object]]:
    rows: list[list[object]] = []
    for party in parties:
        party_changes = [change for change in changes if change.party == party]
        if growing:
            ranked = sorted(
                (change for change in party_changes if change.change_points > 0),
                key=lambda change: (-change.change_points, change.mesa_code),
            )
        else:
            ranked = sorted(
                (change for change in party_changes if change.change_points < 0),
                key=lambda change: (change.change_points, change.mesa_code),
            )
        if limit is not None:
            ranked = ranked[:limit]
        rows.extend(
            _change_row(rank, change)
            for rank, change in enumerate(ranked, start=1)
        )
    return rows


def _party_summary_rows(changes: Sequence[MesaPartyChange]) -> list[list[object]]:
    parties = sorted({change.party for change in changes})
    rows: list[list[object]] = []
    for party in parties:
        party_changes = [change for change in changes if change.party == party]
        increases = [change for change in party_changes if change.change_points > 0]
        decreases = [change for change in party_changes if change.change_points < 0]
        largest_increase = max(
            increases,
            key=lambda change: (change.change_points, change.mesa_code),
            default=None,
        )
        largest_decrease = min(
            decreases,
            key=lambda change: (change.change_points, change.mesa_code),
            default=None,
        )
        total_votes_2023 = sum(change.votes_2023 for change in party_changes)
        total_votes_2026 = sum(change.votes_2026 for change in party_changes)
        total_valid_2023 = sum(change.valid_votes_2023 for change in party_changes)
        total_valid_2026 = sum(change.valid_votes_2026 for change in party_changes)
        total_share_2023 = _ratio(total_votes_2023, total_valid_2023)
        total_share_2026 = _ratio(total_votes_2026, total_valid_2026)
        rows.append(
            [
                party,
                total_votes_2023,
                total_votes_2026,
                total_votes_2026 - total_votes_2023,
                total_share_2023,
                total_share_2026,
                (total_share_2026 - total_share_2023) * 100
                if total_share_2023 is not None and total_share_2026 is not None
                else None,
                sum(change.change_points > 0 for change in party_changes),
                sum(change.change_points < 0 for change in party_changes),
                largest_increase.mesa_code if largest_increase is not None else None,
                largest_increase.change_points if largest_increase is not None else None,
                largest_decrease.mesa_code if largest_decrease is not None else None,
                largest_decrease.change_points if largest_decrease is not None else None,
            ]
        )
    return rows


def _all_change_rows(changes: Sequence[MesaPartyChange]) -> list[list[object]]:
    ranked = sorted(
        changes,
        key=lambda change: (change.party, -change.change_points, change.mesa_code),
    )
    rows: list[list[object]] = []
    previous_party: str | None = None
    rank = 0
    for change in ranked:
        if change.party != previous_party:
            previous_party = change.party
            rank = 1
        else:
            rank += 1
        rows.append(_change_row(rank, change))
    return rows


def generate_report(data_dir: Path, output_path: Path) -> Path:
    """Genera rankings de las mayores subidas y caídas de cuota por mesa."""
    changes = _mesa_changes(data_dir)
    workbook = Workbook()
    active_sheet = workbook.active
    if active_sheet is not None:
        workbook.remove(active_sheet)
    workbook.properties.title = "Ranking de cambios electorales por mesa"
    workbook.properties.subject = (
        "Cambios en cuotas y votos entre Generales 2023 y Generales 2026"
    )

    summary_headers = [
        "Candidatura",
        "Votos 2023",
        "Votos 2026",
        "Variación votos",
        "Cuota 2023",
        "Cuota 2026",
        "Variación cuota (p.p.)",
        "Mesas donde crece",
        "Mesas donde cae",
        "Mesa donde más crece",
        "Mayor subida (p.p.)",
        "Mesa donde más cae",
        "Mayor caída (p.p.)",
    ]
    _append_table(
        workbook,
        "Resumen por candidatura",
        summary_headers,
        _party_summary_rows(changes),
        percentage_headers={"Cuota 2023", "Cuota 2026"},
        point_headers={
            "Variación cuota (p.p.)",
            "Mayor subida (p.p.)",
            "Mayor caída (p.p.)",
        },
    )

    ranking_headers = [
        "Puesto por candidatura",
        "Candidatura",
        "Mesa",
        "Lugar electoral",
        "Votos 2023",
        "Votos 2026",
        "Variación votos",
        "Cuota 2023",
        "Cuota 2026",
        "Variación cuota (p.p.)",
        "Censo 2023",
        "Censo 2026",
        "Participación 2023",
        "Participación 2026",
        "Cambio participación (p.p.)",
    ]
    _append_table(
        workbook,
        "Subidas PP PSOE VOX",
        ranking_headers,
        _ranking_rows(changes, RANKED_PARTIES, growing=True, limit=10),
        percentage_headers={
            "Cuota 2023",
            "Cuota 2026",
            "Participación 2023",
            "Participación 2026",
        },
        point_headers={
            "Variación cuota (p.p.)",
            "Cambio participación (p.p.)",
        },
    )

    all_parties = sorted({change.party for change in changes})
    _append_table(
        workbook,
        "Caídas por candidatura",
        ranking_headers,
        _ranking_rows(changes, all_parties, growing=False, limit=10),
        percentage_headers={
            "Cuota 2023",
            "Cuota 2026",
            "Participación 2023",
            "Participación 2026",
        },
        point_headers={
            "Variación cuota (p.p.)",
            "Cambio participación (p.p.)",
        },
    )
    _append_table(
        workbook,
        "Todas las variaciones",
        ranking_headers,
        _all_change_rows(changes),
        percentage_headers={
            "Cuota 2023",
            "Cuota 2026",
            "Participación 2023",
            "Participación 2026",
        },
        point_headers={
            "Variación cuota (p.p.)",
            "Cambio participación (p.p.)",
        },
    )
    _append_table(
        workbook,
        "Criterios",
        ["Concepto", "Criterio"],
        [
            [
                "Elecciones comparadas",
                "Generales 2023 frente a Generales 2026, para comparar el mismo tipo de elección.",
            ],
            [
                "Orden del ranking",
                "Las subidas y caídas se ordenan por cambio de cuota en puntos "
                "porcentuales, no por variación bruta de votos.",
            ],
            [
                "Cuota",
                "Votos de la candidatura divididos entre votos válidos "
                "(candidaturas más blancos), según los libros fuente.",
            ],
            [
                "Votos y participación",
                "Se muestran también los votos y el censo de ambas elecciones "
                "para contextualizar cada cambio; la participación queda vacía "
                "si la mesa no tiene censo registrado.",
            ],
            [
                "Candidaturas",
                "Se comparan por el nombre registrado. Una candidatura ausente "
                "en un libro se considera con cero votos; no se armonizan "
                "fusiones, coaliciones ni cambios de nombre.",
            ],
            [
                "Interpretación",
                "El cambio por mesa es agregado y no demuestra qué personas "
                "cambiaron su voto.",
            ],
        ],
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    return output_path


def main(argv: Sequence[str] | None = None) -> None:
    project_root = Path(__file__).resolve().parents[2]
    parser = argparse.ArgumentParser(
        description="Rankea las mayores subidas y caídas de candidaturas por mesa."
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
        default=project_root / "ranking_cambios.xlsx",
        help="Ruta del informe Excel generado.",
    )
    args = parser.parse_args(argv)
    output_path = generate_report(args.datos, args.salida)
    print(f"Ranking de cambios creado: {output_path}")


if __name__ == "__main__":
    main()


# Los rankings comparan Generales 2023 con Generales 2026 y ordenan por cambio de cuota en puntos porcentuales; también muestran votos brutos, censo y participación. El libro incluye resumen por candidatura, subidas de PP/PSOE/VOX, caídas por candidatura, todas las variaciones y los criterios usados. Las candidaturas se comparan por su nombre en los libros, sin armonizar cambios de denominación o coalición.

# Algunos resultados: el PP crece más en 02-009-B (+6,91 p.p.); el PSOE, en 05-001-U (+4,76 p.p.); VOX, en 03-007-U (+11,38 p.p.). VOX no pierde cuota en ninguna mesa. Verifiqué los cambios de las 660 combinaciones candidatura-mesa.