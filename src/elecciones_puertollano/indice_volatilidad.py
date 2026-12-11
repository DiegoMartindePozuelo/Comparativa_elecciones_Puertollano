"""Calcula la volatilidad electoral por mesa entre dos elecciones generales."""

from __future__ import annotations

import argparse
from pathlib import Path
from typing import Sequence

from openpyxl import Workbook

if __package__:
    from .comparativa_mesas import (
        ELECTIONS,
        MesaResult,
        _append_table,
        _ratio,
        _read_election,
    )
else:
    from comparativa_mesas import (
        ELECTIONS,
        MesaResult,
        _append_table,
        _ratio,
        _read_election,
    )

GENERAL_ELECTION_KEYS = ("generales_2023", "generales_2026")


def _mesa_key(result: MesaResult) -> tuple[str, str, str]:
    return result.district, result.section, result.mesa


def _share(result: MesaResult, party: str) -> float:
    if result.valid_votes <= 0:
        raise ValueError(
            f"No se puede calcular la cuota electoral de la mesa "
            f"{result.district}-{result.section}-{result.mesa}: "
            "no tiene votos válidos."
        )
    party_votes = result.parties.get(party)
    return (party_votes.votes if party_votes is not None else 0) / result.valid_votes


def _analyze_mesa(
    earlier: MesaResult,
    later: MesaResult,
) -> tuple[float, dict[str, float]]:
    parties = sorted(set(earlier.parties) | set(later.parties))
    changes = {
        party: (_share(later, party) - _share(earlier, party)) * 100
        for party in parties
    }
    volatility = sum(abs(change) for change in changes.values()) / 200
    return volatility, changes


def _percentage_point_change(
    current: float | None,
    previous: float | None,
) -> float | None:
    if current is None or previous is None:
        return None
    return (current - previous) * 100


def _load_results(data_dir: Path) -> dict[str, dict[tuple[str, str, str], MesaResult]]:
    specs = {spec.key: spec for spec in ELECTIONS}
    results = {
        key: {
            _mesa_key(result): result
            for result in _read_election(data_dir, specs[key])
        }
        for key in GENERAL_ELECTION_KEYS
    }
    earlier_keys = set(results["generales_2023"])
    later_keys = set(results["generales_2026"])
    if earlier_keys != later_keys:
        missing_2026 = sorted(earlier_keys - later_keys)
        missing_2023 = sorted(later_keys - earlier_keys)
        raise ValueError(
            "Las elecciones generales no tienen las mismas mesas. "
            f"Faltan en 2026: {missing_2026}; faltan en 2023: {missing_2023}."
        )
    return results


def _build_mesa_rows(
    records: dict[str, dict[tuple[str, str, str], MesaResult]],
) -> tuple[list[str], list[list[object]], list[list[object]]]:
    earlier = records["generales_2023"]
    later = records["generales_2026"]
    analyzed: list[tuple[tuple[str, str, str], MesaResult, MesaResult, float, dict[str, float]]] = []
    for key in earlier:
        first = earlier[key]
        second = later[key]
        volatility, changes = _analyze_mesa(first, second)
        analyzed.append((key, first, second, volatility, changes))
    analyzed.sort(key=lambda result: (-result[3], result[0]))

    headers = [
        "Puesto",
        "Mesa",
        "Lugar electoral",
        "Volatilidad electoral (Pedersen)",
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
        "Candidatura con mayor subida",
        "Subida de cuota (p.p.)",
        "Candidatura con mayor bajada",
        "Bajada de cuota (p.p.)",
    ]
    mesa_rows: list[list[object]] = []
    party_rows: list[list[object]] = []
    for rank, (key, first, second, volatility, changes) in enumerate(analyzed, start=1):
        turnout_2023 = _ratio(first.voters, first.census)
        turnout_2026 = _ratio(second.voters, second.census)
        highest_gain = max(changes.items(), key=lambda item: (item[1], item[0]))
        largest_loss = min(changes.items(), key=lambda item: (item[1], item[0]))
        mesa_rows.append(
            [
                rank,
                f"{key[0]}-{key[1]}-{key[2]}",
                second.polling_place,
                volatility,
                first.census,
                second.census,
                second.census - first.census
                if first.census is not None and second.census is not None
                else None,
                first.voters,
                second.voters,
                second.voters - first.voters,
                turnout_2023,
                turnout_2026,
                _percentage_point_change(turnout_2026, turnout_2023),
                first.valid_votes,
                second.valid_votes,
                second.valid_votes - first.valid_votes,
                highest_gain[0],
                highest_gain[1],
                largest_loss[0],
                largest_loss[1],
            ]
        )
        for party, change in sorted(changes.items()):
            first_votes = first.parties.get(party)
            second_votes = second.parties.get(party)
            party_rows.append(
                [
                    f"{key[0]}-{key[1]}-{key[2]}",
                    second.polling_place,
                    party,
                    first_votes.votes if first_votes is not None else 0,
                    _share(first, party),
                    second_votes.votes if second_votes is not None else 0,
                    _share(second, party),
                    change,
                ]
            )
    return headers, mesa_rows, party_rows


def generate_report(data_dir: Path, output_path: Path) -> Path:
    """Genera un libro Excel ordenado por volatilidad electoral descendente."""
    records = _load_results(data_dir)
    mesa_headers, mesa_rows, party_rows = _build_mesa_rows(records)

    workbook = Workbook()
    active_sheet = workbook.active
    if active_sheet is not None:
        workbook.remove(active_sheet)
    workbook.properties.title = "Índice de volatilidad electoral por mesa"
    workbook.properties.subject = (
        "Comparación de resultados de las elecciones generales de 2023 y 2026"
    )

    _append_table(
        workbook,
        "Índice por mesa",
        mesa_headers,
        mesa_rows,
        percentage_headers={
            "Volatilidad electoral (Pedersen)",
            "Participación 2023",
            "Participación 2026",
        },
        point_headers={
            "Cambio participación (p.p.)",
            "Subida de cuota (p.p.)",
            "Bajada de cuota (p.p.)",
        },
    )
    _append_table(
        workbook,
        "Cambio candidaturas",
        [
            "Mesa",
            "Lugar electoral",
            "Candidatura",
            "Votos 2023",
            "Cuota 2023",
            "Votos 2026",
            "Cuota 2026",
            "Cambio cuota (p.p.)",
        ],
        party_rows,
        percentage_headers={"Cuota 2023", "Cuota 2026"},
        point_headers={"Cambio cuota (p.p.)"},
    )
    _append_table(
        workbook,
        "Metodología",
        ["Concepto", "Criterio"],
        [
            [
                "Índice de Pedersen",
                "La mitad de la suma de las diferencias absolutas entre cuotas "
                "de todas las candidaturas.",
            ],
            [
                "Cuota electoral",
                "Votos de la candidatura divididos entre votos válidos "
                "(candidaturas más blancos), como en los libros fuente.",
            ],
            [
                "Lectura",
                "0 % indica que las cuotas no cambiaron; valores mayores "
                "indican más redistribución del voto entre candidaturas.",
            ],
            [
                "Alcance",
                "Se comparan Generales 2023 y Generales 2026. No se usa "
                "Municipales 2023 porque es otro tipo de elección.",
            ],
            [
                "Límite",
                "Los resultados por mesa son agregados: el índice no permite "
                "identificar si una persona concreta cambió su voto. Las "
                "candidaturas se comparan por el nombre registrado en cada libro.",
            ],
            [
                "Alcance electoral",
                "Una volatilidad alta no demuestra por sí sola que la mesa "
                "decidiera la elección; también deben considerarse los márgenes "
                "entre candidaturas y los resultados del conjunto.",
            ],
        ],
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    return output_path


def main(argv: Sequence[str] | None = None) -> None:
    project_root = Path(__file__).resolve().parents[2]
    parser = argparse.ArgumentParser(
        description="Calcula volatilidad electoral por mesa entre Generales 2023 y 2026."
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
        default=project_root / "indice_volatilidad.xlsx",
        help="Ruta del informe Excel generado.",
    )
    args = parser.parse_args(argv)
    output_path = generate_report(args.datos, args.salida)
    print(f"Informe de volatilidad creado: {output_path}")


if __name__ == "__main__":
    main()

# Con los criterios acordados, los resultados son: 11 bastiones PSOE (5.956 electores censados), 9 bastiones PP (4.151), 37 competitivas (20.770) y 48 volátiles (25.741); 2 mesas no cumplen ningún criterio (978). Los grupos se solapan, así que sus recuentos no se deben sumar como si fueran excluyentes. El censo 2026 falta en una mesa; sus electores quedan sin asignar.