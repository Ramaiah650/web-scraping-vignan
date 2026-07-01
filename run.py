"""CLI entry point for the Vignan ERP scraper."""

from __future__ import annotations

import argparse
from pathlib import Path

from scraper import scrape_from_excel


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Log into Vignan ERP student portal and collect profile data from an Excel list."
    )
    parser.add_argument(
        "--input",
        "-i",
        default="input_regs.xlsx",
        help="Excel file containing registration numbers (default: input_regs.xlsx)",
    )
    parser.add_argument(
        "--output",
        "-o",
        default="output_results.xlsx",
        help="Excel file to write scraped results (default: output_results.xlsx)",
    )
    parser.add_argument(
        "--visible",
        action="store_true",
        help="Show the browser window while scraping",
    )
    parser.add_argument(
        "--delay",
        type=float,
        default=1.0,
        help="Seconds to wait between students (default: 1.0)",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    input_path = Path(args.input).resolve()
    output_path = Path(args.output).resolve()

    if not input_path.exists():
        raise SystemExit(
            f"Input file not found: {input_path}\n"
            "Create an Excel sheet with a column named 'Reg' or 'Registration No'."
        )

    print(f"Input:  {input_path}")
    print(f"Output: {output_path}")
    print("Starting scrape...\n")

    try:
        result_df = scrape_from_excel(
            input_path=input_path,
            output_path=output_path,
            headless=not args.visible,
            delay_seconds=args.delay,
        )
    except PermissionError as exc:
        raise SystemExit(str(exc)) from exc

    success_count = (result_df["Status"] == "success").sum()
    partial_count = (result_df["Status"] == "partial").sum()
    print(f"\nDone. {success_count}/{len(result_df)} students scraped successfully.", end="")
    if partial_count:
        print(f" ({partial_count} partial)", end="")
    print()
    print(f"Results saved to: {output_path}")


if __name__ == "__main__":
    main()
