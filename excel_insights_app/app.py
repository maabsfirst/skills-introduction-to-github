import argparse
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

import matplotlib.pyplot as plt
import pandas as pd
from pptx import Presentation
from pptx.util import Inches


@dataclass
class ChartInfo:
    title: str
    path: Path


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Clean an Excel file, generate charts, and build a PowerPoint report."
        )
    )
    parser.add_argument("input", type=Path, help="Path to the Excel file to analyze.")
    parser.add_argument(
        "--sheet",
        type=str,
        default=None,
        help="Optional sheet name or index to read from the Excel file.",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=Path("output"),
        help="Directory where cleaned data, charts, and PPTX are written.",
    )
    parser.add_argument(
        "--missing-threshold",
        type=float,
        default=0.5,
        help="Maximum fraction of missing values allowed per column.",
    )
    return parser.parse_args()


def clean_dataframe(df: pd.DataFrame, missing_threshold: float) -> pd.DataFrame:
    df = df.copy()
    df.columns = [str(col).strip() for col in df.columns]
    df = df.dropna(axis=0, how="all").dropna(axis=1, how="all")

    missing_fraction = df.isna().mean()
    keep_columns = missing_fraction[missing_fraction <= missing_threshold].index
    df = df[keep_columns]

    df = df.drop_duplicates()
    return df


def summarize_dataframe(df: pd.DataFrame) -> list[str]:
    rows, cols = df.shape
    numeric_cols = df.select_dtypes(include="number").columns.tolist()
    categorical_cols = [
        col for col in df.columns if col not in numeric_cols
    ]
    summary = [
        f"Rows: {rows}",
        f"Columns: {cols}",
        f"Numeric columns: {len(numeric_cols)}",
        f"Categorical columns: {len(categorical_cols)}",
    ]
    return summary


def generate_charts(df: pd.DataFrame, output_dir: Path) -> list[ChartInfo]:
    output_dir.mkdir(parents=True, exist_ok=True)
    charts: list[ChartInfo] = []

    numeric_cols = df.select_dtypes(include="number").columns.tolist()
    for col in numeric_cols:
        fig, ax = plt.subplots(figsize=(6, 4))
        ax.hist(df[col].dropna(), bins=20, color="#4C78A8", edgecolor="white")
        ax.set_title(f"Distribution of {col}")
        ax.set_xlabel(col)
        ax.set_ylabel("Count")
        chart_path = output_dir / f"{col}_hist.png"
        fig.tight_layout()
        fig.savefig(chart_path, dpi=150)
        plt.close(fig)
        charts.append(ChartInfo(title=f"Distribution of {col}", path=chart_path))

    for col in df.columns:
        if col in numeric_cols:
            continue
        value_counts = df[col].astype(str).value_counts().head(20)
        if value_counts.empty:
            continue
        fig, ax = plt.subplots(figsize=(6, 4))
        value_counts.sort_values().plot.barh(ax=ax, color="#F58518")
        ax.set_title(f"Top values for {col}")
        ax.set_xlabel("Count")
        ax.set_ylabel(col)
        chart_path = output_dir / f"{col}_bar.png"
        fig.tight_layout()
        fig.savefig(chart_path, dpi=150)
        plt.close(fig)
        charts.append(ChartInfo(title=f"Top values for {col}", path=chart_path))

    return charts


def add_bullets(slide, title: str, bullets: Iterable[str]) -> None:
    title_shape = slide.shapes.title
    title_shape.text = title
    body_shape = slide.shapes.placeholders[1]
    text_frame = body_shape.text_frame
    text_frame.clear()
    for idx, bullet in enumerate(bullets):
        if idx == 0:
            text_frame.text = bullet
        else:
            paragraph = text_frame.add_paragraph()
            paragraph.text = bullet
            paragraph.level = 0


def build_presentation(
    output_path: Path,
    summary: list[str],
    charts: list[ChartInfo],
    df: pd.DataFrame,
) -> None:
    presentation = Presentation()

    title_slide = presentation.slides.add_slide(presentation.slide_layouts[0])
    title_slide.shapes.title.text = "Excel Insights Report"
    title_slide.placeholders[1].text = "Auto-generated summary, charts, and highlights"

    summary_slide = presentation.slides.add_slide(presentation.slide_layouts[1])
    add_bullets(summary_slide, "Dataset overview", summary)

    insights_slide = presentation.slides.add_slide(presentation.slide_layouts[1])
    numeric_summary = df.select_dtypes(include="number").describe().round(2)
    insights = ["Key numeric highlights:"]
    if not numeric_summary.empty:
        for col in numeric_summary.columns:
            stats = numeric_summary[col]
            insights.append(
                f"{col}: mean {stats['mean']}, min {stats['min']}, max {stats['max']}"
            )
    else:
        insights.append("No numeric columns available for statistical summary.")
    add_bullets(insights_slide, "Highlights", insights)

    for chart in charts:
        chart_slide = presentation.slides.add_slide(presentation.slide_layouts[5])
        chart_slide.shapes.title.text = chart.title
        chart_slide.shapes.add_picture(
            str(chart.path), Inches(1), Inches(1.5), width=Inches(8)
        )

    presentation.save(output_path)


def main() -> None:
    args = parse_args()

    if not args.input.exists():
        raise FileNotFoundError(f"Input file not found: {args.input}")

    output_dir = args.output_dir
    output_dir.mkdir(parents=True, exist_ok=True)

    df = pd.read_excel(args.input, sheet_name=args.sheet)
    cleaned_df = clean_dataframe(df, args.missing_threshold)

    cleaned_path = output_dir / "cleaned_data.xlsx"
    cleaned_df.to_excel(cleaned_path, index=False)

    charts = generate_charts(cleaned_df, output_dir / "charts")
    summary = summarize_dataframe(cleaned_df)

    ppt_path = output_dir / "report.pptx"
    build_presentation(ppt_path, summary, charts, cleaned_df)

    print("Report generated successfully:")
    print(f"- Cleaned data: {cleaned_path}")
    print(f"- Charts: {output_dir / 'charts'}")
    print(f"- PowerPoint: {ppt_path}")


if __name__ == "__main__":
    main()
