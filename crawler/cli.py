"""Unified CLI for Module 1 automated data crawlers."""
from __future__ import annotations

import argparse
import json
from pathlib import Path
from typing import Any, Sequence

from .codis_rain import download_codis_rainfall
from .nanhua_web import download_nanhua_reports
from .wrasb_forecast import download_wrasb_forecast

DEFAULT_OUT_DIR = Path(__file__).resolve().parent.parent / "output" / "crawler_test"
VALID_SOURCES = ("wrasb", "nanhua", "codis")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="python -m auto_report.crawler",
        description="Automated data downloader for Nanhua Reservoir flood event reports.",
    )
    parser.add_argument("--start", required=True, help="Start date (YYYY-MM-DD)")
    parser.add_argument("--end", required=True, help="End date (YYYY-MM-DD)")
    parser.add_argument(
        "--out",
        type=Path,
        default=DEFAULT_OUT_DIR,
        help=f"Output directory (default: {DEFAULT_OUT_DIR})",
    )
    parser.add_argument(
        "--sources",
        default=",".join(VALID_SOURCES),
        help="Comma-separated sources to run: wrasb,nanhua,codis",
    )
    parser.add_argument(
        "--reservoir",
        default="南化水庫",
        help="Target reservoir name for WRASB forecast (default: 南化水庫)",
    )
    parser.add_argument(
        "--env-file",
        type=Path,
        default=None,
        help="Optional path to .env file for Nanhua Web credentials",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Check endpoint reachability and configuration without downloading files",
    )
    return parser


def parse_sources(raw: str) -> list[str]:
    sources = [s.strip().lower() for s in raw.split(",") if s.strip()]
    invalid = [s for s in sources if s not in VALID_SOURCES]
    if invalid:
        raise ValueError(f"Invalid source(s): {invalid}. Valid: {list(VALID_SOURCES)}")
    if not sources:
        raise ValueError("At least one source must be specified.")
    return sources


def run_crawlers(args: argparse.Namespace) -> dict[str, Any]:
    sources = parse_sources(args.sources)
    results: dict[str, Any] = {}
    errors: dict[str, str] = {}

    for src in sources:
        try:
            if src == "wrasb":
                results["wrasb"] = download_wrasb_forecast(
                    start_date=args.start,
                    out_dir=args.out,
                    reservoir=args.reservoir,
                    dry_run=args.dry_run,
                )
            elif src == "nanhua":
                results["nanhua"] = download_nanhua_reports(
                    start_date=args.start,
                    end_date=args.end,
                    out_dir=args.out,
                    env_path=args.env_file,
                    dry_run=args.dry_run,
                )
            elif src == "codis":
                results["codis"] = download_codis_rainfall(
                    start_date=args.start,
                    end_date=args.end,
                    out_dir=args.out,
                    dry_run=args.dry_run,
                )
        except Exception as exc:
            errors[src] = f"{type(exc).__name__}: {exc}"

    return {"results": results, "errors": errors}


def main(argv: Sequence[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    summary = run_crawlers(args)
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 1 if summary["errors"] else 0


if __name__ == "__main__":
    raise SystemExit(main())
