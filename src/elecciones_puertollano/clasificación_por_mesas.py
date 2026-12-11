"""Clasifica las mesas por fortaleza partidista, competitividad y volatilidad."""

from __future__ import annotations

import argparse
from dataclasses import dataclass
from pathlib import Path
from typing import Sequence

from openpyxl import Workbook

if __package__:
    from .comparativa_mesas import (
        MesaResult,
        _append_table,
        _ratio,
    )
    from .indice_volatilidad import _analyze_mesa, _load_results
else:
    from comparativa_mesas import (
        MesaResult,
        _append_table,
        _ratio,
    )
    from indice_volatilidad import _analyze_mesa, _load_results


GROUPS = ("Bastiones PSOE", "Bastiones PP", "Competitivas", "Volátiles")


@dataclass(frozen=True)
class MesaClassification:
    district: str
    section: str
    mesa: str
    polling_place: str
    census: int | None
    psoe_share: float
    pp_share: float
    top_two_margin: float | None
    volatility: float
    groups: tuple[str, ...]

    @property
    def code(self) -> str:
        return f"{self.district}-{self.section}-{self.mesa}"


def _share(result: MesaResult, party: str) -> float:
    if result.valid_votes <= 0:
        raise ValueError(
            f"No se puede calcular la cuota de {party} en la mesa "
            f"{result.district}-{result.section}-{result.mesa}: "
            "no tiene votos válidos."
        )
    party_result = result.parties.get(party)
    return (party_result.votes if party_result is not None else 0) / result.valid_votes


def _classify_mesas(data_dir: Path) -> list[MesaClassification]:
    general_results = _load_results(data_dir)
    general_2023 = general_results["generales_2023"]
    general_2026 = general_results["generales_2026"]

    classifications: list[MesaClassification] = []
    for key, current in general_2026.items():
        previous = general_2023[key]
        psoe_share = _share(current, "PSOE")
        pp_share = _share(current, "PP")
        candidate_shares = sorted(
            (_share(current, party) for party in current.parties),
            reverse=True,
        )
        top_two_margin = (
            (candidate_shares[0] - candidate_shares[1]) * 100
            if len(candidate_shares) >= 2
            else None
        )
        volatility, _ = _analyze_mesa(previous, current)

        groups: list[str] = []
        if psoe_share > 0.45:
            groups.append("Bastiones PSOE")
        if pp_share > 0.45:
            groups.append("Bastiones PP")
        if top_two_margin is not None and top_two_margin < 10:
            groups.append("Competitivas")
        if volatility > 0.10:
            groups.append("Volátiles")

        classifications.append(
            MesaClassification(
                district=current.district,
                section=current.section,
                mesa=current.mesa,
                polling_place=current.polling_place,
                census=current.census,
                psoe_share=psoe_share,
                pp_share=pp_share,
                top_two_margin=top_two_margin,
                volatility=volatility,
                groups=tuple(groups),
            )
        )
    return sorted(
        classifications,
        key=lambda mesa: (mesa.district, mesa.section, mesa.mesa),
    )


def _summary_rows(
    classifications: Sequence[MesaClassification],
) -> list[list[object]]:
    total_known_census = sum(mesa.census or 0 for mesa in classifications)
    groups = (*GROUPS, "Sin categoría")
    rows: list[list[object]] = []
    for group in groups:
        members = [
            mesa
            for mesa in classifications
            if group in mesa.groups
            or (group == "Sin categoría" and not mesa.groups)
        ]
        electors = sum(mesa.census or 0 for mesa in members)
        rows.append(
            [
                group,
                len(members),
                sum(mesa.census is not None for mesa in members),
                sum(mesa.census is None for mesa in members),
                electors,
                _ratio(electors, total_known_census),
                sum(mesa.volatility for mesa in members) / len(members)
                if members
                else None,
            ]
        )
    rows.append(
        [
            "TOTAL (mesas únicas)",
            len(classifications),
            sum(mesa.census is not None for mesa in classifications),
            sum(mesa.census is None for mesa in classifications),
            total_known_census,
            _ratio(total_known_census, total_known_census),
            sum(mesa.volatility for mesa in classifications) / len(classifications),
        ]
    )
    return rows


def _mesa_rows(
    classifications: Sequence[MesaClassification],
) -> list[list[object]]:
    return [
        [
            mesa.code,
            mesa.polling_place,
            mesa.census,
            mesa.psoe_share,
            mesa.pp_share,
            mesa.top_two_margin,
            mesa.volatility,
            ", ".join(mesa.groups) if mesa.groups else "Sin categoría",
        ]
        for mesa in classifications
    ]


def _group_rows(
    classifications: Sequence[MesaClassification],
) -> list[list[object]]:
    rows: list[list[object]] = []
    for group in (*GROUPS, "Sin categoría"):
        members = [
            mesa
            for mesa in classifications
            if group in mesa.groups
            or (group == "Sin categoría" and not mesa.groups)
        ]
        for mesa in members:
            rows.append(
                [
                    group,
                    mesa.code,
                    mesa.polling_place,
                    mesa.census,
                    mesa.psoe_share,
                    mesa.pp_share,
                    mesa.top_two_margin,
                    mesa.volatility,
                ]
            )
    return rows


def generate_report(data_dir: Path, output_path: Path) -> Path:
    """Genera un libro con las mesas clasificadas y electores por grupo."""
    classifications = _classify_mesas(data_dir)
    if not classifications:
        raise ValueError("No se encontraron mesas para clasificar.")

    workbook = Workbook()
    active_sheet = workbook.active
    if active_sheet is not None:
        workbook.remove(active_sheet)
    workbook.properties.title = "Clasificación electoral de mesas"
    workbook.properties.subject = (
        "Bastiones, competitividad y volatilidad por mesa"
    )

    _append_table(
        workbook,
        "Resumen grupos",
        [
            "Grupo",
            "Mesas",
            "Mesas con censo",
            "Mesas sin censo",
            "Electores (censo 2026 conocido)",
            "% del censo conocido",
            "Volatilidad media (Pedersen)",
        ],
        _summary_rows(classifications),
        percentage_headers={"% del censo conocido"},
    )
    _append_table(
        workbook,
        "Clasificación mesas",
        [
            "Mesa",
            "Lugar electoral",
            "Electores (censo 2026)",
            "Cuota PSOE 2026",
            "Cuota PP 2026",
            "Diferencia entre las dos más votadas (p.p.)",
            "Volatilidad Pedersen 2023-2026",
            "Grupos",
        ],
        _mesa_rows(classifications),
        percentage_headers={
            "Cuota PSOE 2026",
            "Cuota PP 2026",
            "Volatilidad Pedersen 2023-2026",
        },
        point_headers={"Diferencia entre las dos más votadas (p.p.)"},
    )
    _append_table(
        workbook,
        "Mesas por grupo",
        [
            "Grupo",
            "Mesa",
            "Lugar electoral",
            "Electores (censo 2026)",
            "Cuota PSOE 2026",
            "Cuota PP 2026",
            "Diferencia entre las dos más votadas (p.p.)",
            "Volatilidad Pedersen 2023-2026",
        ],
        _group_rows(classifications),
        percentage_headers={
            "Cuota PSOE 2026",
            "Cuota PP 2026",
            "Volatilidad Pedersen 2023-2026",
        },
        point_headers={"Diferencia entre las dos más votadas (p.p.)"},
    )
    _append_table(
        workbook,
        "Criterios",
        ["Criterio", "Definición"],
        [
            [
                "Bastiones PSOE / PP",
                "La candidatura supera el 45 % de los votos válidos en Generales 2026.",
            ],
            [
                "Competitivas",
                "La diferencia entre las dos candidaturas más votadas en Generales "
                "2026 es menor de 10 puntos porcentuales.",
            ],
            [
                "Volátiles",
                "Índice de Pedersen superior al 10 % entre Generales 2023 y 2026.",
            ],
            [
                "Solapamiento",
                "Una mesa puede pertenecer a más de un grupo. «Sin categoría» "
                "reúne las mesas que no cumplen ninguno de los criterios.",
            ],
            [
                "Electores",
                "Se suma el censo de Generales 2026. La mesa sin censo se cuenta "
                "como mesa del grupo, pero sus electores quedan sin asignar.",
            ],
            [
                "Porcentaje del censo",
                "Electores censados del grupo divididos entre el total de censo "
                "conocido. Como los grupos se solapan, los porcentajes pueden "
                "sumar más del 100 %.",
            ],
        ],
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    return output_path


def main(argv: Sequence[str] | None = None) -> None:
    project_root = Path(__file__).resolve().parents[2]
    parser = argparse.ArgumentParser(
        description="Clasifica las mesas y suma los electores por grupo."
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
        default=project_root / "clasificacion_por_mesas.xlsx",
        help="Ruta del informe Excel generado.",
    )
    args = parser.parse_args(argv)
    output_path = generate_report(args.datos, args.salida)
    print(f"Informe de clasificación creado: {output_path}")


if __name__ == "__main__":
    main()