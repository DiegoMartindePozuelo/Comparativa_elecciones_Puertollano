"""Compara los resultados electorales de Puertollano mesa a mesa."""

from __future__ import annotations

import argparse
from dataclasses import dataclass
from pathlib import Path
from typing import Sequence

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


@dataclass(frozen=True)
class ElectionSpec:
    key: str
    label: str
    filename: str
    sheet_name: str
    date: str
    district_col: int
    section_col: int
    mesa_col: int
    census_col: int
    voters_col: int
    abstentions_col: int
    valid_col: int
    candidates_col: int
    blank_col: int
    null_col: int
    party_start_col: int


@dataclass(frozen=True)
class PartyResult:
    votes: int


@dataclass(frozen=True)
class MesaResult:
    district: str
    section: str
    mesa: str
    polling_place: str
    census: int | None
    voters: int
    abstentions: int | None
    valid_votes: int
    candidate_votes: int
    blank_votes: int
    null_votes: int
    parties: dict[str, PartyResult]


ELECTIONS = (
    ElectionSpec(
        key="generales_2023",
        label="Generales 2023",
        filename="resultados_puertollano_Generales_2023.xlsm",
        sheet_name="Resultados 2023",
        date="23/07/2023",
        district_col=2,
        section_col=3,
        mesa_col=4,
        census_col=5,
        voters_col=6,
        abstentions_col=8,
        valid_col=10,
        candidates_col=11,
        blank_col=12,
        null_col=14,
        party_start_col=16,
    ),
    ElectionSpec(
        key="generales_2026",
        label="Generales 2026",
        filename="resultados_puertollano_Generales_2026.xlsm",
        sheet_name="Resultados 2026",
        date="29/11/2026",
        district_col=2,
        section_col=3,
        mesa_col=4,
        census_col=5,
        voters_col=6,
        abstentions_col=8,
        valid_col=10,
        candidates_col=11,
        blank_col=12,
        null_col=14,
        party_start_col=16,
    ),
    ElectionSpec(
        key="municipales_2023",
        label="Municipales 2023",
        filename="resultados_puertollano_Municipales_2023.xlsm",
        sheet_name="Municipales 2023",
        date="28/05/2023",
        district_col=1,
        section_col=2,
        mesa_col=3,
        census_col=4,
        voters_col=5,
        abstentions_col=7,
        valid_col=9,
        candidates_col=10,
        blank_col=11,
        null_col=13,
        party_start_col=15,
    ),
)

HEADER_ROW = 5
FIRST_DATA_ROW = HEADER_ROW + 1
COMMON_PARTIES = ("PSOE", "PP", "VOX", "FO")


def _code(value: object, width: int) -> str:
    if isinstance(value, (int, float)) and float(value).is_integer():
        text = str(int(value))
    else:
        text = str(value).strip()
    return text.zfill(width)


def _count(value: object, field: str, row_number: int) -> int:
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise ValueError(f"Fila {row_number}: valor no numérico en «{field}»: {value!r}")
    if not float(value).is_integer():
        raise ValueError(f"Fila {row_number}: se esperaba un entero en «{field}»: {value!r}")
    return int(value)


def _optional_count(value: object, field: str, row_number: int) -> int | None:
    if value is None:
        return None
    return _count(value, field, row_number)


def _party_name(header: object) -> str:
    name = str(header).strip()
    suffix = " (Votos)"
    if name.endswith(suffix):
        name = name[: -len(suffix)].strip()
    return name


def _read_election(data_dir: Path, spec: ElectionSpec) -> list[MesaResult]:
    path = data_dir / spec.filename
    if not path.is_file():
        raise FileNotFoundError(f"No se encuentra el archivo de entrada: {path}")

    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        if spec.sheet_name not in workbook.sheetnames:
            raise ValueError(
                f"El archivo {path.name} no contiene la hoja «{spec.sheet_name}»."
            )
        sheet = workbook[spec.sheet_name]
        headers = next(
            sheet.iter_rows(
                min_row=HEADER_ROW,
                max_row=HEADER_ROW,
                values_only=True,
            )
        )
        party_columns: list[tuple[str, int]] = []
        for column in range(spec.party_start_col, len(headers), 2):
            header = headers[column]
            if header is None:
                continue
            party_columns.append((_party_name(header), column))
        if not party_columns:
            raise ValueError(f"No se encontraron candidaturas en {path.name}.")

        results: list[MesaResult] = []
        seen_keys: set[tuple[str, str, str]] = set()
        for row_number, row in enumerate(
            sheet.iter_rows(min_row=FIRST_DATA_ROW, values_only=True),
            start=FIRST_DATA_ROW,
        ):
            if not row or row[0] is None:
                continue
            polling_place = str(row[0]).strip()
            if polling_place.upper().startswith("TOTAL"):
                continue

            key_values = (
                row[spec.district_col],
                row[spec.section_col],
                row[spec.mesa_col],
            )
            if any(value is None for value in key_values):
                raise ValueError(
                    f"Fila {row_number} de {path.name}: identificación de mesa incompleta."
                )
            key = (
                _code(key_values[0], 2),
                _code(key_values[1], 3),
                str(key_values[2]).strip(),
            )
            if key in seen_keys:
                raise ValueError(
                    f"Identificación de mesa duplicada en {path.name}, "
                    f"fila {row_number}: {'-'.join(key)}."
                )
            seen_keys.add(key)

            parties: dict[str, PartyResult] = {}
            for name, column in party_columns:
                if name in parties:
                    raise ValueError(f"Candidatura duplicada en {path.name}: {name}.")
                value = row[column] if column < len(row) else None
                votes = 0 if value is None else _count(value, name, row_number)
                parties[name] = PartyResult(votes=votes)

            results.append(
                MesaResult(
                    district=key[0],
                    section=key[1],
                    mesa=key[2],
                    polling_place=polling_place,
                    census=_optional_count(row[spec.census_col], "Censo", row_number),
                    voters=_count(row[spec.voters_col], "Votantes", row_number),
                    abstentions=_optional_count(
                        row[spec.abstentions_col], "Abstenciones", row_number
                    ),
                    valid_votes=_count(row[spec.valid_col], "Votos válidos", row_number),
                    candidate_votes=_count(
                        row[spec.candidates_col], "Votos a candidaturas", row_number
                    ),
                    blank_votes=_count(row[spec.blank_col], "Votos en blanco", row_number),
                    null_votes=_count(row[spec.null_col], "Votos nulos", row_number),
                    parties=parties,
                )
            )
        if not results:
            raise ValueError(f"No se encontraron resultados por mesa en {path.name}.")
        return results
    finally:
        workbook.close()


def _ratio(numerator: int, denominator: int | None) -> float | None:
    return numerator / denominator if denominator else None


def _style_sheet(
    sheet,
    headers: Sequence[str],
    percentage_headers: set[str] | None = None,
    point_headers: set[str] | None = None,
) -> None:
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.row_dimensions[1].height = 30
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4E78")
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    percentage_headers = percentage_headers or set()
    point_headers = point_headers or set()
    for index, header in enumerate(headers, start=1):
        letter = get_column_letter(index)
        if header in percentage_headers:
            for cell in sheet.iter_cols(
                min_col=index, max_col=index, min_row=2, max_row=sheet.max_row
            ):
                for value in cell:
                    value.number_format = "0.00%"
        elif header in point_headers:
            for cell in sheet.iter_cols(
                min_col=index, max_col=index, min_row=2, max_row=sheet.max_row
            ):
                for value in cell:
                    value.number_format = "0.00"
        width = min(max(len(header) + 2, 12), 34)
        if "Lugar" in header:
            width = 28
        sheet.column_dimensions[letter].width = width


def _append_table(
    workbook: Workbook,
    title: str,
    headers: Sequence[str],
    rows: Sequence[Sequence[object]],
    percentage_headers: set[str] | None = None,
    point_headers: set[str] | None = None,
) -> None:
    sheet = workbook.create_sheet(title)
    sheet.append(list(headers))
    for row in rows:
        sheet.append(list(row))
    _style_sheet(sheet, headers, percentage_headers, point_headers)


def _build_summary_rows(
    records: dict[str, list[MesaResult]],
) -> tuple[list[str], list[list[object]]]:
    parties_in_order: list[str] = []
    for spec in ELECTIONS:
        for result in records[spec.key]:
            for party in result.parties:
                if party not in parties_in_order:
                    parties_in_order.append(party)

    headers = [
        "Elección",
        "Fecha",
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
    for party in parties_in_order:
        headers.extend((f"{party} votos", f"{party} % de válidos"))

    rows: list[list[object]] = []
    for spec in ELECTIONS:
        results = records[spec.key]
        totals = {
            "census": sum(item.census or 0 for item in results),
            "registered_census_mesas": sum(item.census is not None for item in results),
            "voters": sum(item.voters for item in results),
            "registered_census_voters": sum(
                item.voters for item in results if item.census is not None
            ),
            "abstentions": sum(item.abstentions or 0 for item in results),
            "valid": sum(item.valid_votes for item in results),
            "candidate": sum(item.candidate_votes for item in results),
            "blank": sum(item.blank_votes for item in results),
            "null": sum(item.null_votes for item in results),
        }
        row: list[object] = [
            spec.label,
            spec.date,
            len(results),
            totals["registered_census_mesas"],
            totals["census"],
            totals["voters"],
            totals["registered_census_voters"],
            _ratio(totals["registered_census_voters"], totals["census"]),
            totals["abstentions"],
            _ratio(totals["abstentions"], totals["census"]),
            totals["valid"],
            totals["candidate"],
            totals["blank"],
            _ratio(totals["blank"], totals["valid"]),
            totals["null"],
            _ratio(totals["null"], totals["voters"]),
        ]
        party_totals = {
            party: sum(item.parties.get(party, PartyResult(0)).votes for item in results)
            for party in parties_in_order
        }
        for party in parties_in_order:
            votes = party_totals[party] if party in results[0].parties else None
            row.extend((votes, _ratio(votes, totals["valid"]) if votes is not None else None))
        rows.append(row)
    return headers, rows


def _build_mesa_rows(
    records: dict[str, list[MesaResult]],
) -> list[list[object]]:
    rows: list[list[object]] = []
    for spec in ELECTIONS:
        for item in records[spec.key]:
            rows.append(
                [
                    spec.label,
                    item.polling_place,
                    item.district,
                    item.section,
                    item.mesa,
                    item.census,
                    item.voters,
                    _ratio(item.voters, item.census),
                    item.abstentions,
                    item.valid_votes,
                    item.candidate_votes,
                    item.blank_votes,
                    item.null_votes,
                ]
            )
    return rows


def _build_party_rows(
    records: dict[str, list[MesaResult]],
) -> list[list[object]]:
    rows: list[list[object]] = []
    for spec in ELECTIONS:
        for item in records[spec.key]:
            for party, result in item.parties.items():
                rows.append(
                    [
                        spec.label,
                        item.polling_place,
                        item.district,
                        item.section,
                        item.mesa,
                        party,
                        result.votes,
                        _ratio(result.votes, item.valid_votes),
                    ]
                )
    return rows


def _build_general_comparison_rows(
    records: dict[str, list[MesaResult]],
) -> tuple[list[str], list[list[object]]]:
    by_election = {
        spec.key: {
            (item.district, item.section, item.mesa): item
            for item in records[spec.key]
        }
        for spec in ELECTIONS[:2]
    }
    earlier = by_election["generales_2023"]
    later = by_election["generales_2026"]
    if earlier.keys() != later.keys():
        missing_2026 = sorted(earlier.keys() - later.keys())
        missing_2023 = sorted(later.keys() - earlier.keys())
        raise ValueError(
            "Las elecciones generales no tienen las mismas mesas. "
            f"Faltan en 2026: {missing_2026}; faltan en 2023: {missing_2023}."
        )

    headers = [
        "Distrito",
        "Sección",
        "Mesa",
        "Lugar electoral 2023",
        "Lugar electoral 2026",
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
        party for party in COMMON_PARTIES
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
        participation_2023 = _ratio(first.voters, first.census)
        participation_2026 = _ratio(second.voters, second.census)
        row: list[object] = [
            first.district,
            first.section,
            first.mesa,
            first.polling_place,
            second.polling_place,
            first.census,
            second.census,
            second.census - first.census
            if first.census is not None and second.census is not None
            else None,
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
            first_votes = first.parties[party].votes
            second_votes = second.parties[party].votes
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
    """Genera un libro Excel con resumen, resultados por mesa y cambios generales."""
    records = {spec.key: _read_election(data_dir, spec) for spec in ELECTIONS}
    expected_keys = {
        (item.district, item.section, item.mesa)
        for item in records[ELECTIONS[0].key]
    }
    for spec in ELECTIONS[1:]:
        election_keys = {
            (item.district, item.section, item.mesa)
            for item in records[spec.key]
        }
        if election_keys != expected_keys:
            missing = sorted(expected_keys - election_keys)
            extra = sorted(election_keys - expected_keys)
            raise ValueError(
                f"Las mesas de «{spec.label}» no coinciden con Generales 2023. "
                f"Faltan: {missing}; adicionales: {extra}."
            )

    workbook = Workbook()
    active_sheet = workbook.active
    if active_sheet is not None:
        workbook.remove(active_sheet)
    workbook.properties.title = "Comparativa electoral por mesas - Puertollano"
    workbook.properties.subject = "Elecciones generales 2023 y 2026 y municipales 2023"

    summary_headers, summary_rows = _build_summary_rows(records)
    percentage_headers = {
        "Participación",
        "Abstención",
        "% en blanco sobre válidos",
        "% nulos sobre votantes",
    }
    percentage_headers.update(
        header for header in summary_headers if "% de válidos" in header
    )
    _append_table(
        workbook,
        "Resumen",
        summary_headers,
        summary_rows,
        percentage_headers=percentage_headers,
    )

    mesa_headers = [
        "Elección",
        "Lugar electoral",
        "Distrito",
        "Sección",
        "Mesa",
        "Censo",
        "Votantes",
        "Participación",
        "Abstenciones",
        "Votos válidos",
        "Votos a candidaturas",
        "Votos en blanco",
        "Votos nulos",
    ]
    _append_table(
        workbook,
        "Resultados por mesa",
        mesa_headers,
        _build_mesa_rows(records),
        percentage_headers={"Participación"},
    )

    party_headers = [
        "Elección",
        "Lugar electoral",
        "Distrito",
        "Sección",
        "Mesa",
        "Candidatura",
        "Votos",
        "% de votos válidos",
    ]
    _append_table(
        workbook,
        "Candidaturas por mesa",
        party_headers,
        _build_party_rows(records),
        percentage_headers={"% de votos válidos"},
    )

    general_headers, general_rows = _build_general_comparison_rows(records)
    general_percentage_headers = {
        "Participación 2023",
        "Participación 2026",
    }
    general_percentage_headers.update(
        header for header in general_headers if "% válidos" in header
    )
    general_point_headers = {
        header for header in general_headers if "(p.p.)" in header
    }
    _append_table(
        workbook,
        "Cambio Generales",
        general_headers,
        general_rows,
        percentage_headers=general_percentage_headers,
        point_headers=general_point_headers,
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    return output_path


def main(argv: Sequence[str] | None = None) -> None:
    project_root = Path(__file__).resolve().parents[2]
    parser = argparse.ArgumentParser(
        description="Compara los resultados electorales de Puertollano por mesa."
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
        default=project_root / "comparativa_mesas.xlsx",
        help="Ruta del informe Excel generado.",
    )
    args = parser.parse_args(argv)
    output_path = generate_report(args.datos, args.salida)
    print(f"Informe comparativo creado: {output_path}")


if __name__ == "__main__":
    main()