"""Genera gráficos para los estudios electorales de Puertollano."""

from __future__ import annotations

import argparse
from pathlib import Path
from typing import Sequence, TypedDict

import matplotlib.pyplot as plt
from matplotlib.backends.backend_pdf import PdfPages
from matplotlib.ticker import PercentFormatter

if __package__:
    from .clasificación_por_mesas import _classify_mesas
    from .comparativa_mesas import ELECTIONS, MesaResult, _ratio, _read_election
    from .indice_volatilidad import _analyze_mesa, _load_results
else:
    from clasificación_por_mesas import _classify_mesas
    from comparativa_mesas import ELECTIONS, MesaResult, _ratio, _read_election
    from indice_volatilidad import _analyze_mesa, _load_results

ELECTION_ORDER = ("municipales_2023", "generales_2023", "generales_2026")
ELECTION_LABELS = {
    "municipales_2023": "Municipales 2023",
    "generales_2023": "Generales 2023",
    "generales_2026": "Generales 2026",
}
CORE_PARTIES = ("PSOE", "PP", "VOX", "FO")
CLASSIFICATION_GROUPS = (
    "Bastiones PSOE",
    "Bastiones PP",
    "Competitivas",
    "Volátiles",
    "Sin categoría",
)


class CityTotals(TypedDict):
    census: int
    voters: int
    abstentions: int
    valid_votes: int
    participation: float | None
    abstention_rate: float | None
    party_votes: dict[str, int]


def _mesa_key(result: MesaResult) -> tuple[str, str, str]:
    return result.district, result.section, result.mesa


def _load_elections(data_dir: Path) -> dict[str, list[MesaResult]]:
    specs = {spec.key: spec for spec in ELECTIONS}
    general_results = _load_results(data_dir)
    return {
        "municipales_2023": _read_election(data_dir, specs["municipales_2023"]),
        "generales_2023": sorted(
            general_results["generales_2023"].values(), key=_mesa_key
        ),
        "generales_2026": sorted(
            general_results["generales_2026"].values(), key=_mesa_key
        ),
    }


def _city_totals(results: Sequence[MesaResult]) -> CityTotals:
    census = sum(result.census or 0 for result in results)
    registered_voters = sum(
        result.voters for result in results if result.census is not None
    )
    abstentions = sum(result.abstentions or 0 for result in results)
    valid_votes = sum(result.valid_votes for result in results)
    party_votes: dict[str, int] = {}
    for result in results:
        for party, candidate in result.parties.items():
            party_votes[party] = party_votes.get(party, 0) + candidate.votes
    return {
        "census": census,
        "voters": registered_voters,
        "abstentions": abstentions,
        "valid_votes": valid_votes,
        "participation": _ratio(registered_voters, census),
        "abstention_rate": _ratio(abstentions, census),
        "party_votes": party_votes,
    }


def _district_totals(
    results: Sequence[MesaResult],
) -> dict[str, dict[str, int | float | None]]:
    grouped: dict[str, list[MesaResult]] = {}
    for result in results:
        grouped.setdefault(result.district, []).append(result)
    totals: dict[str, dict[str, int | float | None]] = {}
    for district, mesas in grouped.items():
        census = sum(mesa.census or 0 for mesa in mesas)
        voters = sum(mesa.voters for mesa in mesas if mesa.census is not None)
        totals[district] = {
            "census": census,
            "participation": _ratio(voters, census),
        }
    return totals


def _save_figure(
    figure,
    filename: str,
    output_dir: Path,
    pdf: PdfPages,
) -> None:
    figure.tight_layout()
    figure.savefig(output_dir / filename, dpi=180, bbox_inches="tight")
    pdf.savefig(figure, bbox_inches="tight")
    plt.close(figure)


def _plot_overall_participation(
    elections: dict[str, list[MesaResult]],
    output_dir: Path,
    pdf: PdfPages,
) -> None:
    totals = {
        key: _city_totals(elections[key])
        for key in ELECTION_ORDER
    }
    labels = [ELECTION_LABELS[key] for key in ELECTION_ORDER]
    participation = [totals[key]["participation"] for key in ELECTION_ORDER]
    abstention = [totals[key]["abstention_rate"] for key in ELECTION_ORDER]
    participation_heights = [
        value if value is not None else float("nan") for value in participation
    ]
    abstention_heights = [
        value if value is not None else float("nan") for value in abstention
    ]
    positions = list(range(len(labels)))
    width = 0.36

    figure, axis = plt.subplots(figsize=(10, 5.5))
    bars_participation = axis.bar(
        [position - width / 2 for position in positions],
        participation_heights,
        width,
        label="Participación",
        color="#2878B5",
    )
    bars_abstention = axis.bar(
        [position + width / 2 for position in positions],
        abstention_heights,
        width,
        label="Abstención",
        color="#E1812C",
    )
    axis.set_xticks(positions, labels)
    axis.set_ylim(0, 1)
    axis.yaxis.set_major_formatter(PercentFormatter(1))
    axis.set_ylabel("Porcentaje del censo conocido")
    axis.set_title("Participación y abstención en Puertollano")
    axis.legend()
    axis.bar_label(
        bars_participation,
        labels=[f"{value:.1%}" if value is not None else "" for value in participation],
        padding=3,
    )
    axis.bar_label(
        bars_abstention,
        labels=[f"{value:.1%}" if value is not None else "" for value in abstention],
        padding=3,
    )
    axis.text(
        0.01,
        -0.19,
        "En Generales 2026, la mesa sin censo registrado no entra en estas tasas.",
        transform=axis.transAxes,
        fontsize=9,
    )
    _save_figure(figure, "01_participacion_abstencion.png", output_dir, pdf)


def _plot_party_shares(
    elections: dict[str, list[MesaResult]],
    output_dir: Path,
    pdf: PdfPages,
) -> None:
    figure, axes = plt.subplots(1, 3, figsize=(18, 7))
    for axis, key in zip(axes, ELECTION_ORDER):
        totals = _city_totals(elections[key])
        valid_votes = int(totals["valid_votes"])
        party_votes = totals["party_votes"]
        ordered = sorted(
            party_votes,
            key=lambda party: (party_votes[party] / valid_votes, party),
        )
        shares = [party_votes[party] / valid_votes for party in ordered]
        bars = axis.barh(ordered, shares, color="#4C78A8")
        axis.set_xlim(0, max(shares, default=0.1) * 1.18)
        axis.xaxis.set_major_formatter(PercentFormatter(1))
        axis.set_title(ELECTION_LABELS[key])
        axis.set_xlabel("% de votos válidos")
        axis.bar_label(bars, labels=[f"{share:.1%}" for share in shares], padding=3)
    figure.suptitle("Cuota de voto por candidatura y elección", fontsize=15)
    _save_figure(figure, "02_cuota_por_eleccion.png", output_dir, pdf)


def _plot_district_participation(
    elections: dict[str, list[MesaResult]],
    output_dir: Path,
    pdf: PdfPages,
) -> None:
    district_results = {
        key: _district_totals(elections[key])
        for key in ELECTION_ORDER
    }
    districts = sorted(district_results["generales_2023"])
    positions = list(range(len(districts)))
    width = 0.25
    colors = ("#72B7B2", "#4C78A8", "#F58518")

    figure, axis = plt.subplots(figsize=(11, 5.5))
    for offset, key in enumerate(ELECTION_ORDER):
        rates = [
            district_results[key][district]["participation"]
            for district in districts
        ]
        values = [rate if rate is not None else float("nan") for rate in rates]
        bars = axis.bar(
            [position + (offset - 1) * width for position in positions],
            values,
            width,
            label=ELECTION_LABELS[key],
            color=colors[offset],
        )
        axis.bar_label(
            bars,
            labels=[f"{rate:.1%}" if rate is not None else "" for rate in rates],
            padding=2,
            fontsize=8,
        )
    axis.set_xticks(positions, districts)
    axis.set_xlabel("Distrito (DIS)")
    axis.set_ylabel("Participación")
    axis.yaxis.set_major_formatter(PercentFormatter(1))
    axis.set_ylim(0, 1)
    axis.set_title("Participación por distrito y elección")
    axis.legend()
    _save_figure(figure, "03_participacion_por_distrito.png", output_dir, pdf)


def _plot_district_party_change(
    elections: dict[str, list[MesaResult]],
    output_dir: Path,
    pdf: PdfPages,
) -> None:
    earlier = {_mesa_key(result): result for result in elections["generales_2023"]}
    later = {_mesa_key(result): result for result in elections["generales_2026"]}
    districts = sorted({key[0] for key in earlier})
    figure, axes = plt.subplots(2, 2, figsize=(12, 8), sharex=True)
    for axis, party in zip(axes.flat, CORE_PARTIES):
        changes: list[float] = []
        for district in districts:
            district_mesas = [key for key in earlier if key[0] == district]
            old_votes = 0
            new_votes = 0
            for key in district_mesas:
                old_party = earlier[key].parties.get(party)
                new_party = later[key].parties.get(party)
                if old_party is not None:
                    old_votes += old_party.votes
                if new_party is not None:
                    new_votes += new_party.votes
            old_valid = sum(earlier[key].valid_votes for key in district_mesas)
            new_valid = sum(later[key].valid_votes for key in district_mesas)
            changes.append(
                (new_votes / new_valid - old_votes / old_valid) * 100
            )
        colors = ["#54A24B" if value >= 0 else "#E45756" for value in changes]
        bars = axis.bar(districts, changes, color=colors)
        axis.axhline(0, color="black", linewidth=0.8)
        axis.set_title(party)
        axis.set_ylabel("Cambio de cuota (p.p.)")
        axis.bar_label(bars, fmt="%.1f", padding=2, fontsize=8)
    figure.suptitle("Cambio de cuota por distrito: Generales 2023–2026", fontsize=15)
    _save_figure(figure, "04_cambio_partidos_por_distrito.png", output_dir, pdf)


def _plot_mesa_participation_change(
    elections: dict[str, list[MesaResult]],
    output_dir: Path,
    pdf: PdfPages,
) -> None:
    earlier = {_mesa_key(result): result for result in elections["generales_2023"]}
    later = {_mesa_key(result): result for result in elections["generales_2026"]}
    points = []
    for key in sorted(earlier):
        first, second = earlier[key], later[key]
        if first.census and second.census:
            points.append(
                (
                    key,
                    first.voters / first.census,
                    second.voters / second.census,
                    second.voters / second.census - first.voters / first.census,
                )
            )

    figure, axis = plt.subplots(figsize=(8, 7))
    districts = sorted({point[0][0] for point in points})
    palette = plt.get_cmap("tab10")
    for index, district in enumerate(districts):
        district_points = [point for point in points if point[0][0] == district]
        axis.scatter(
            [point[1] for point in district_points],
            [point[2] for point in district_points],
            label=f"Distrito {district}",
            color=palette(index),
            alpha=0.8,
        )
    axis.plot([0, 1], [0, 1], linestyle="--", color="gray", label="Sin cambio")
    axis.set_xlim(0.35, 1)
    axis.set_ylim(0.35, 1)
    axis.xaxis.set_major_formatter(PercentFormatter(1))
    axis.yaxis.set_major_formatter(PercentFormatter(1))
    axis.set_xlabel("Participación Generales 2023")
    axis.set_ylabel("Participación Generales 2026")
    axis.set_title("Cambio de participación por mesa")
    axis.legend(ncol=2, fontsize=8)
    largest_moves = sorted(points, key=lambda point: point[3])
    for point in largest_moves[:3] + largest_moves[-3:]:
        mesa_code = "-".join(point[0])
        axis.annotate(mesa_code, (point[1], point[2]), xytext=(4, 4), textcoords="offset points")
    axis.text(
        0.01,
        -0.16,
        "Se muestran 65 mesas: la participación 2026 no puede calcularse donde falta el censo.",
        transform=axis.transAxes,
        fontsize=9,
    )
    _save_figure(figure, "05_cambio_participacion_por_mesa.png", output_dir, pdf)


def _plot_volatility(
    elections: dict[str, list[MesaResult]],
    output_dir: Path,
    pdf: PdfPages,
) -> None:
    earlier = {_mesa_key(result): result for result in elections["generales_2023"]}
    later = {_mesa_key(result): result for result in elections["generales_2026"]}
    volatility = []
    for key in sorted(earlier):
        index, _ = _analyze_mesa(earlier[key], later[key])
        volatility.append((key, index))
    top = sorted(volatility, key=lambda item: (-item[1], item[0]))[:10]
    labels = ["-".join(key) for key, _ in reversed(top)]
    values = [value for _, value in reversed(top)]

    figure, axis = plt.subplots(figsize=(9, 6))
    bars = axis.barh(labels, values, color="#B279A2")
    axis.xaxis.set_major_formatter(PercentFormatter(1))
    axis.set_xlabel("Índice de Pedersen")
    axis.set_title("10 mesas con mayor volatilidad electoral")
    axis.bar_label(bars, fmt=lambda value: f"{value:.1%}", padding=3)
    _save_figure(figure, "06_volatilidad_top10_mesas.png", output_dir, pdf)


def _plot_party_changes_by_mesa(
    elections: dict[str, list[MesaResult]],
    output_dir: Path,
    pdf: PdfPages,
) -> None:
    earlier = {_mesa_key(result): result for result in elections["generales_2023"]}
    later = {_mesa_key(result): result for result in elections["generales_2026"]}
    figure, axes = plt.subplots(1, 3, figsize=(18, 8))
    for axis, party in zip(axes, ("PP", "PSOE", "VOX")):
        changes = []
        for key in sorted(earlier):
            first, second = earlier[key], later[key]
            first_party = first.parties.get(party)
            second_party = second.parties.get(party)
            old_share = (
                first_party.votes / first.valid_votes if first_party is not None else 0
            )
            new_share = (
                second_party.votes / second.valid_votes
                if second_party is not None
                else 0
            )
            changes.append((key, (new_share - old_share) * 100))
        increases = sorted(
            (item for item in changes if item[1] > 0),
            key=lambda item: (-item[1], item[0]),
        )[:5]
        decreases = sorted(
            (item for item in changes if item[1] < 0),
            key=lambda item: (item[1], item[0]),
        )[:5]
        selected = sorted(decreases + increases, key=lambda item: item[1])
        labels = ["-".join(key) for key, _ in selected]
        values = [value for _, value in selected]
        colors = ["#E45756" if value < 0 else "#54A24B" for value in values]
        bars = axis.barh(labels, values, color=colors)
        axis.axvline(0, color="black", linewidth=0.8)
        axis.set_title(party)
        axis.set_xlabel("Cambio de cuota (p.p.)")
        axis.bar_label(bars, fmt="%.1f", padding=2, fontsize=8)
        if not decreases:
            axis.text(0.5, 0.02, "Sin caídas de cuota", transform=axis.transAxes, ha="center")
    figure.suptitle("Mesas con mayores subidas y caídas de cuota", fontsize=15)
    _save_figure(figure, "07_cambios_pp_psoe_vox_por_mesa.png", output_dir, pdf)


def _plot_citywide_party_change(
    elections: dict[str, list[MesaResult]],
    output_dir: Path,
    pdf: PdfPages,
) -> None:
    earlier = _city_totals(elections["generales_2023"])
    later = _city_totals(elections["generales_2026"])
    earlier_votes = earlier["party_votes"]
    later_votes = later["party_votes"]
    earlier_valid = int(earlier["valid_votes"])
    later_valid = int(later["valid_votes"])
    parties = sorted(set(earlier_votes) | set(later_votes))
    changes = []
    for party in parties:
        old_share = earlier_votes.get(party, 0) / earlier_valid
        new_share = later_votes.get(party, 0) / later_valid
        changes.append((party, (new_share - old_share) * 100))
    changes.sort(key=lambda item: (item[1], item[0]))
    labels = [party for party, _ in changes]
    values = [value for _, value in changes]
    colors = ["#E45756" if value < 0 else "#54A24B" for value in values]

    figure, axis = plt.subplots(figsize=(9, 6))
    bars = axis.barh(labels, values, color=colors)
    axis.axvline(0, color="black", linewidth=0.8)
    axis.set_xlabel("Cambio de cuota (p.p.)")
    axis.set_title("Cambio de cuota por candidatura en Puertollano")
    axis.bar_label(bars, fmt="%.1f", padding=3)
    _save_figure(figure, "08_cambio_global_por_candidatura.png", output_dir, pdf)


def _plot_classification(
    data_dir: Path,
    output_dir: Path,
    pdf: PdfPages,
) -> None:
    classifications = _classify_mesas(data_dir)
    total_census = sum(mesa.census or 0 for mesa in classifications)
    counts: dict[str, int] = {}
    electors: dict[str, int] = {}
    for group in CLASSIFICATION_GROUPS:
        members = [
            mesa
            for mesa in classifications
            if group in mesa.groups
            or (group == "Sin categoría" and not mesa.groups)
        ]
        counts[group] = len(members)
        electors[group] = sum(mesa.census or 0 for mesa in members)

    figure, axes = plt.subplots(1, 2, figsize=(13, 6))
    positions = list(range(len(CLASSIFICATION_GROUPS)))
    labels = ["PSOE", "PP", "Competitivas", "Volátiles", "Sin categoría"]
    bars_mesas = axes[0].bar(positions, [counts[group] for group in CLASSIFICATION_GROUPS], color="#4C78A8")
    axes[0].set_ylabel("Mesas")
    axes[0].set_title("Mesas por grupo")
    axes[0].set_xticks(positions, labels, rotation=25, ha="right")
    axes[0].bar_label(bars_mesas)
    bars_electors = axes[1].bar(
        positions,
        [electors[group] for group in CLASSIFICATION_GROUPS],
        color="#F58518",
    )
    axes[1].set_ylabel("Electores (censo 2026 conocido)")
    axes[1].set_title("Electores por grupo")
    axes[1].set_xticks(positions, labels, rotation=25, ha="right")
    axes[1].bar_label(bars_electors, fmt="%.0f")
    figure.suptitle(
        f"Clasificación de mesas (censo conocido total: {total_census:,})",
        fontsize=14,
    )
    figure.text(
        0.5,
        0.015,
        "Los grupos se solapan; una mesa puede contarse en más de un grupo. "
        "El censo de una mesa no está registrado.",
        ha="center",
        fontsize=9,
    )
    _save_figure(figure, "09_clasificacion_mesas_electores.png", output_dir, pdf)


def generate_charts(data_dir: Path, output_dir: Path) -> Path:
    """Genera PNG y un PDF multipágina con gráficos de todos los estudios."""
    elections = _load_elections(data_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = output_dir / "graficos_estudios_electorales.pdf"
    with PdfPages(pdf_path) as pdf:
        _plot_overall_participation(elections, output_dir, pdf)
        _plot_party_shares(elections, output_dir, pdf)
        _plot_district_participation(elections, output_dir, pdf)
        _plot_district_party_change(elections, output_dir, pdf)
        _plot_mesa_participation_change(elections, output_dir, pdf)
        _plot_volatility(elections, output_dir, pdf)
        _plot_party_changes_by_mesa(elections, output_dir, pdf)
        _plot_citywide_party_change(elections, output_dir, pdf)
        _plot_classification(data_dir, output_dir, pdf)
    return pdf_path


def main(argv: Sequence[str] | None = None) -> None:
    project_root = Path(__file__).resolve().parents[2]
    parser = argparse.ArgumentParser(
        description="Genera gráficos de los estudios electorales de Puertollano."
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
        default=project_root / "graficos_estudios",
        help="Carpeta de salida para los PNG y el PDF.",
    )
    args = parser.parse_args(argv)
    pdf_path = generate_charts(args.datos, args.salida)
    print(f"Gráficos creados en {args.salida}; informe PDF: {pdf_path}")


if __name__ == "__main__":
    main()