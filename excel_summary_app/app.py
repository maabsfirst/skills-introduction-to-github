#!/usr/bin/env python3
"""Summarize Excel workbooks into readable text output."""

from __future__ import annotations

import argparse
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

import pandas as pd


@dataclass
class SheetSummary:
    name: str
    rows: int
    columns: int
    missing_total: int
    column_details: list[str]
    numeric_details: list[str]
    categorical_details: list[str]


def load_workbook(path: Path) -> pd.ExcelFile:
    if not path.exists():
        raise FileNotFoundError(f"Excel file not found: {path}")
    return pd.ExcelFile(path)


def summarize_sheet(name: str, frame: pd.DataFrame) -> SheetSummary:
    rows, columns = frame.shape
    missing_total = int(frame.isna().sum().sum())

    column_details = []
    for column in frame.columns:
        missing = int(frame[column].isna().sum())
        dtype = str(frame[column].dtype)
        column_details.append(f"- {column}: {dtype}, missing {missing}")

    numeric_details = []
    numeric_frame = frame.select_dtypes(include="number")
    if not numeric_frame.empty:
        desc = numeric_frame.describe().transpose()
        for column, stats in desc.iterrows():
            numeric_details.append(
                "- {col}: count={count:.0f}, mean={mean:.2f}, std={std:.2f}, "
                "min={min:.2f}, max={max:.2f}".format(
                    col=column,
                    count=stats.get("count", 0),
                    mean=stats.get("mean", 0),
                    std=stats.get("std", 0),
                    min=stats.get("min", 0),
                    max=stats.get("max", 0),
                )
            )

    categorical_details = []
    categorical_frame = frame.select_dtypes(exclude="number")
    if not categorical_frame.empty:
        for column in categorical_frame.columns:
            values = (
                categorical_frame[column]
                .dropna()
                .astype(str)
                .value_counts()
                .head(3)
            )
            if values.empty:
                continue
            formatted = ", ".join([f"{val} ({cnt})" for val, cnt in values.items()])
            categorical_details.append(f"- {column}: top values {formatted}")

    return SheetSummary(
        name=name,
        rows=rows,
        columns=columns,
        missing_total=missing_total,
        column_details=column_details,
        numeric_details=numeric_details,
        categorical_details=categorical_details,
    )


def render_summary(path: Path, summaries: Iterable[SheetSummary]) -> str:
    lines = [f"Workbook summary: {path.name}", ""]
    for summary in summaries:
        lines.append(f"Sheet: {summary.name}")
        lines.append(f"- Rows: {summary.rows}")
        lines.append(f"- Columns: {summary.columns}")
        lines.append(f"- Missing values: {summary.missing_total}")
        if summary.column_details:
            lines.append("- Column details:")
            lines.extend(summary.column_details)
        if summary.numeric_details:
            lines.append("- Numeric summary:")
            lines.extend(summary.numeric_details)
        if summary.categorical_details:
            lines.append("- Categorical summary:")
            lines.extend(summary.categorical_details)
        lines.append("")
    return "\n".join(lines).strip()


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Summarize Excel workbooks with per-sheet statistics."
    )
    parser.add_argument("excel_file", type=Path, help="Path to an .xlsx or .xls file")
    parser.add_argument(
        "--output",
        type=Path,
        help="Optional output file to save the summary text",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    workbook = load_workbook(args.excel_file)
    summaries = []
    for sheet_name in workbook.sheet_names:
        frame = workbook.parse(sheet_name)
        summaries.append(summarize_sheet(sheet_name, frame))
    output = render_summary(args.excel_file, summaries)

    if args.output:
        args.output.write_text(output, encoding="utf-8")
        print(f"Summary saved to {args.output}")
    else:
        print(output)


if __name__ == "__main__":
    main()
