"""Compara participación y abstención por mesa entre tres elecciones."""

from __future__ import annotations

import argparse
from pathlib import Path
from typing import Sequence

from openpyxl import Workbook

if __package__:
    from .comparativa_mesas import ELECTIONS, MesaResult, _append_table, _ratio, _read_election
else:
    from comparativa_mesas import ELECTIONS, MesaResult, _append_table, _ratio, _read_election

ELECTION_KEYS = (
    "municipales_2023",
    "generales_2023",
    "generales_2026",
)


def _difference(current: int | None, previous: int | None) -> int | None:
    if current is None or previous is None:
        return None
    return current - previous


def _rate(value: int | None, census: int | None) -> float | None:
    if value is None:
        return None
    return _ratio(value, census)


def _percentage_point_change(
    current: float | None,
    previous: float | None,
) -> float | None:
    if current is None or previous is None:
        return None
    return (current - previous) * 100


def _mesa_key(result: MesaResult) -> tuple[str, str, str]:
    return result.district, result.section, result.mesa


def _build_rows(data_dir: Path) -> tuple[list[str], list[list[object]]]:
    specs = {spec.key: spec for spec in ELECTIONS}
    records = {
        key: {
            _mesa_key(result): result
            for result in _read_election(data_dir, specs[key])
        }
        for key in ELECTION_KEYS
    }

    reference_keys = set(records[ELECTION_KEYS[0]])
    for key in ELECTION_KEYS[1:]:
        mesa_keys = set(records[key])
        if mesa_keys != reference_keys:
            missing = sorted(reference_keys - mesa_keys)
            extra = sorted(mesa_keys - reference_keys)
            raise ValueError(
                f"Las mesas de «{specs[key].label}» no coinciden con "
                f"«{specs[ELECTION_KEYS[0]].label}». "
                f"Faltan: {missing}; adicionales: {extra}."
            )

    headers = [
        "Mesa",
        "Lugar electoral",
        "% Participación Municipal 2023",
        "% Participación General 2023",
        "% Participación General 2026",
        "Variación participación M23->G23 (p.p.)",
        "Variación participación G23->G26 (p.p.)",
        "Votantes Municipal 2023",
        "Votantes General 2023",
        "Votantes General 2026",
        "Variación votantes M23->G23 (personas)",
        "Variación votantes G23->G26 (personas)",
        "Censo Municipal 2023",
        "Censo General 2023",
        "Censo General 2026",
        "% Abstención Municipal 2023",
        "% Abstención General 2023",
        "% Abstención General 2026",
        "Variación abstención M23->G23 (p.p.)",
        "Variación abstención G23->G26 (p.p.)",
        "Abstenciones Municipal 2023",
        "Abstenciones General 2023",
        "Abstenciones General 2026",
        "Variación abstenciones M23->G23 (personas)",
        "Variación abstenciones G23->G26 (personas)",
    ]
    rows: list[list[object]] = []
    municipal_key, general_2023_key, general_2026_key = ELECTION_KEYS
    for key in sorted(reference_keys):
        municipal = records[municipal_key][key]
        general_2023 = records[general_2023_key][key]
        general_2026 = records[general_2026_key][key]

        municipal_participation = _rate(municipal.voters, municipal.census)
        general_2023_participation = _rate(
            general_2023.voters, general_2023.census
        )
        general_2026_participation = _rate(
            general_2026.voters, general_2026.census
        )
        municipal_abstention = _rate(municipal.abstentions, municipal.census)
        general_2023_abstention = _rate(
            general_2023.abstentions, general_2023.census
        )
        general_2026_abstention = _rate(
            general_2026.abstentions, general_2026.census
        )

        rows.append(
            [
                f"{key[0]}-{key[1]}-{key[2]}",
                municipal.polling_place,
                municipal_participation,
                general_2023_participation,
                general_2026_participation,
                _percentage_point_change(
                    general_2023_participation, municipal_participation
                ),
                _percentage_point_change(
                    general_2026_participation, general_2023_participation
                ),
                municipal.voters,
                general_2023.voters,
                general_2026.voters,
                _difference(general_2023.voters, municipal.voters),
                _difference(general_2026.voters, general_2023.voters),
                municipal.census,
                general_2023.census,
                general_2026.census,
                municipal_abstention,
                general_2023_abstention,
                general_2026_abstention,
                _percentage_point_change(
                    general_2023_abstention, municipal_abstention
                ),
                _percentage_point_change(
                    general_2026_abstention, general_2023_abstention
                ),
                municipal.abstentions,
                general_2023.abstentions,
                general_2026.abstentions,
                _difference(general_2023.abstentions, municipal.abstentions),
                _difference(general_2026.abstentions, general_2023.abstentions),
            ]
        )
    return headers, rows


def generate_report(data_dir: Path, output_path: Path) -> Path:
    """Genera un Excel con participación, abstención y cambios por mesa."""
    headers, rows = _build_rows(data_dir)
    workbook = Workbook()
    active_sheet = workbook.active
    if active_sheet is not None:
        workbook.remove(active_sheet)
    workbook.properties.title = "Participación y abstención por mesa - Puertollano"
    workbook.properties.subject = (
        "Comparativa entre municipales 2023 y elecciones generales 2023 y 2026"
    )

    percentage_headers = {
        "% Participación Municipal 2023",
        "% Participación General 2023",
        "% Participación General 2026",
        "% Abstención Municipal 2023",
        "% Abstención General 2023",
        "% Abstención General 2026",
    }
    point_headers = {header for header in headers if "(p.p.)" in header}
    _append_table(
        workbook,
        "Participación por mesa",
        headers,
        rows,
        percentage_headers=percentage_headers,
        point_headers=point_headers,
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    return output_path


def main(argv: Sequence[str] | None = None) -> None:
    project_root = Path(__file__).resolve().parents[2]
    parser = argparse.ArgumentParser(
        description="Compara participación y abstención entre elecciones por mesa."
    )
    parser.add_argument(
        "--datos",
        type=Path,
        default=project_root / "Datos",
        help="Carpeta con los tres libros XLSM (por defecto: ./Datos).",
    )
    parser.add_argument(
        "--salida",
        type=Path,
        default=project_root / "comparativa_abstencion_participacion.xlsx",
        help="Ruta del informe Excel generado.",
    )
    args = parser.parse_args(argv)
    output_path = generate_report(args.datos, args.salida)
    print(f"Informe comparativo creado: {output_path}")


if __name__ == "__main__":
    main()