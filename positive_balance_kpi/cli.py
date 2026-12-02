"""Single-file and isolated batch command-line execution.

Batch configuration precedence: defaults, explicit filename-derived country,
explicit command-line values, then per-file overrides. Dictionary-valued
manual_inputs/column_map are merged in that order; an explicit null manual
value means unavailable, not zero. Filename metadata is used only when the
user supplies --country-from-filename; no other reporting metadata is inferred.
"""

from __future__ import annotations

import argparse
from concurrent.futures import ProcessPoolExecutor, as_completed
from datetime import datetime
from decimal import Decimal
import json
import os
from pathlib import Path
import re
import sys
import tempfile
from typing import Any

from .engine import Parameters, calculate


PARAMETER_NAMES = ("reporting_date", "currency", "country", "stock_year", "amount_unit")
CONFIG_NAMES = set(PARAMETER_NAMES) | {"manual_inputs", "header_row", "column_map"}
EXTENSIONS = {".xlsx", ".xlsm"}


class ConfigurationError(ValueError):
    """Invalid or unsafe command-line/file configuration."""


def _object_without_duplicates(pairs):
    result = {}
    for key, value in pairs:
        if key in result:
            raise ConfigurationError(f"Duplicate JSON key: {key!r}")
        result[key] = value
    return result


def _reject_constant(value):
    raise ConfigurationError(f"Non-standard JSON numeric constant: {value}")


def read_json_object(path: Path) -> dict[str, Any]:
    with path.open("r", encoding="utf-8-sig") as stream:
        value = json.load(stream, parse_float=Decimal,
                          object_pairs_hook=_object_without_duplicates,
                          parse_constant=_reject_constant)
    if not isinstance(value, dict):
        raise ConfigurationError(f"{path.name} must contain a JSON object")
    return value


def _reporting_date(value: Any) -> datetime:
    if not isinstance(value, str) or not re.fullmatch(r"\d{4}-\d{2}-\d{2}", value):
        raise ConfigurationError("reporting_date must be an explicit date in YYYY-MM-DD format")
    try:
        return datetime.strptime(value, "%Y-%m-%d")
    except ValueError as exc:
        raise ConfigurationError(f"Invalid reporting_date: {value!r}") from exc


def _check_layer(layer: Any, label: str) -> dict[str, Any]:
    if not isinstance(layer, dict):
        raise ConfigurationError(f"{label} must be a JSON object")
    unknown = set(layer) - CONFIG_NAMES
    if unknown:
        raise ConfigurationError(f"Unknown keys in {label}: {', '.join(sorted(unknown))}")
    for name in ("manual_inputs", "column_map"):
        if name in layer and not isinstance(layer[name], dict):
            raise ConfigurationError(f"{label}.{name} must be a JSON object")
    for key, value in layer.get("manual_inputs", {}).items():
        if value is not None and (isinstance(value, bool) or not isinstance(value, (int, float, Decimal))):
            raise ConfigurationError(f"{label}.manual_inputs[{key!r}] must be a number or null")
    return layer


def _merge_layers(*layers: dict[str, Any]) -> dict[str, Any]:
    result: dict[str, Any] = {}
    for layer in layers:
        for key, value in layer.items():
            if key in {"manual_inputs", "column_map"}:
                result[key] = {**result.get(key, {}), **value}
            else:
                result[key] = value
    return result


def _ensure_output_safe(path: Path, protected: set[Path], overwrite: bool) -> None:
    if path.resolve() in protected:
        raise ConfigurationError(f"Output would overwrite an input or parameter file: {path}")
    if path.exists() and not overwrite:
        raise FileExistsError(f"Output already exists; use --overwrite to replace it: {path}")
    if path.exists() and not path.is_file():
        raise ConfigurationError(f"Output is not a regular file: {path}")


def write_json_atomic(path: Path, value: Any, *, overwrite: bool = False) -> None:
    """Write complete JSON in the destination directory, then publish atomically.

    A hard link publishes a new file without a check-then-replace race. Existing
    files are replaced only when --overwrite was explicitly supplied. The
    temporary file is on the same filesystem as its destination.
    """
    path.parent.mkdir(parents=True, exist_ok=True)
    temp_path = None
    try:
        with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", newline="\n",
                                         prefix=f".{path.name}.", suffix=".tmp",
                                         dir=path.parent, delete=False) as stream:
            temp_path = Path(stream.name)
            json.dump(value, stream, ensure_ascii=False, indent=2, allow_nan=False)
            stream.write("\n")
            stream.flush()
            os.fsync(stream.fileno())
        if overwrite:
            os.replace(temp_path, path)
            temp_path = None
        else:
            os.link(temp_path, path)
    finally:
        if temp_path is not None:
            temp_path.unlink(missing_ok=True)


def make_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="positive-balance-kpi",
        description="Recreate the audited positive-balance KPI reports using only the Base worksheet.",
        epilog="Exit codes: 0 processed; 2 input/configuration/processing failure; 3 unavailable results with --require-complete. No Excel application or macro execution is used.",
        formatter_class=argparse.ArgumentDefaultsHelpFormatter,
    )
    parser.add_argument("input", type=Path, help="One .xlsx/.xlsm file, or a folder of these files")
    output = parser.add_mutually_exclusive_group(required=True)
    output.add_argument("--output", type=Path, help="Destination JSON for a single workbook")
    output.add_argument("--output-dir", type=Path, help="Destination folder for batch JSON and batch_manifest.json")
    parser.add_argument("--reporting-date", help="YYYY-MM-DD; required unless explicitly supplied in --batch-config")
    parser.add_argument("--currency", help="Uppercase three-letter currency code; required unless supplied in config")
    country = parser.add_mutually_exclusive_group()
    country.add_argument("--country", help="Country label; required unless supplied in config or --country-from-filename is used")
    country.add_argument("--country-from-filename", action="store_true", help="Use each input filename's stem exactly as its country label; per-file config can override it. No date or currency is inferred")
    parser.add_argument("--stock-year", type=int, help="Explicit stock-vintage year; required unless supplied in config")
    parser.add_argument("--amount-unit", choices=("units", "thousands"), help="Unit of raw Base amounts; required unless supplied in config. No conversion is applied")
    parser.add_argument("--manual-inputs", type=Path, help="JSON object mapping audited manual cell IDs to numbers or null")
    parser.add_argument("--batch-config", type=Path, help="JSON with defaults and files[relative/path.xlsx] overrides; also usable for a single file")
    parser.add_argument("--header-row", type=int, help="Explicit 1-based Base header row; otherwise detect it")
    parser.add_argument("--column-map", type=Path, help="JSON object mapping canonical field names to source header labels")
    parser.add_argument("--recursive", action="store_true", help="Include subfolders when input is a folder")
    parser.add_argument("--jobs", type=int, default=1, help="Number of independent worker processes for a folder")
    parser.add_argument("--overwrite", action="store_true", help="Replace existing output files explicitly")
    parser.add_argument("--require-complete", action="store_true", help="Save reports but return exit 3 when any result is unavailable/undefined/error")
    return parser


def _configuration(args, relative_inputs):
    defaults, overrides = {}, {}
    if args.batch_config:
        config = read_json_object(args.batch_config)
        unknown = set(config) - {"defaults", "files"}
        if unknown:
            raise ConfigurationError(f"Unknown batch-config keys: {', '.join(sorted(unknown))}")
        defaults = _check_layer(config.get("defaults", {}), "defaults")
        overrides = config.get("files", {})
        if not isinstance(overrides, dict):
            raise ConfigurationError("batch-config files must be an object keyed by relative input path")
        for key, value in overrides.items():
            if not isinstance(key, str) or "\\" in key or Path(key).is_absolute() or ".." in Path(key).parts:
                raise ConfigurationError("Per-file configuration keys must be relative paths using '/' and no '..'")
            _check_layer(value, f"files[{key!r}]")
        unused = set(overrides) - set(relative_inputs)
        if unused:
            raise ConfigurationError(f"Batch-config file keys do not match selected inputs: {', '.join(sorted(unused))}")
    command_line = {name: getattr(args, name) for name in PARAMETER_NAMES if getattr(args, name) is not None}
    if args.manual_inputs:
        command_line["manual_inputs"] = read_json_object(args.manual_inputs)
    if args.column_map:
        command_line["column_map"] = read_json_object(args.column_map)
    if args.header_row is not None:
        command_line["header_row"] = args.header_row
    _check_layer(command_line, "command line")
    return defaults, command_line, overrides


def _make_job(input_path, output_path, relative_input, args, layers, protected):
    defaults, command_line, per_file = layers
    filename_country = {"country": input_path.stem} if args.country_from_filename else {}
    config = _merge_layers(defaults, filename_country, command_line, per_file)
    missing = [name for name in PARAMETER_NAMES if config.get(name) is None]
    if missing:
        raise ConfigurationError("Missing explicit reporting parameters: " + ", ".join(missing))
    parameter_values = {name: config[name] for name in PARAMETER_NAMES}
    parameter_values["reporting_date"] = _reporting_date(parameter_values["reporting_date"])
    parameters = Parameters(**parameter_values)
    country_source = ("per_file_config" if "country" in per_file else
                      "command_line" if "country" in command_line else
                      "filename" if args.country_from_filename else "defaults")
    header_row = config.get("header_row")
    if header_row is not None and (isinstance(header_row, bool) or not isinstance(header_row, int) or header_row < 1):
        raise ConfigurationError("header_row must be a positive 1-based integer")
    column_map = config.get("column_map")
    if column_map is not None and not all(isinstance(k, str) and isinstance(v, str) and v.strip() for k, v in column_map.items()):
        raise ConfigurationError("column_map must map canonical field names to nonempty header labels")
    _ensure_output_safe(output_path, protected, args.overwrite)
    return {
        "input": str(input_path), "output": str(output_path), "relative_input": relative_input,
        "parameters": parameters, "manual_inputs": config.get("manual_inputs"),
        "country_source": country_source,
        "header_row": header_row, "column_map": column_map,
        "overwrite": args.overwrite, "require_complete": args.require_complete,
        "protected_paths": [str(path) for path in protected],
    }


def _failure(input_path, output_path, relative_input, exc):
    return {"input": str(input_path), "relative_input": relative_input, "output": str(output_path),
            "status": "error", "exit_code": 2,
            "error": {"type": type(exc).__name__, "message": str(exc)}}


def _run_job(job):
    """Top-level function so process workers also work with Windows spawn."""
    try:
        report = calculate(job["input"], job["parameters"], manual_inputs=job["manual_inputs"],
                           header_row=job["header_row"], column_map=job["column_map"])
        report = {**report, "parameter_sources": {
            **report.get("parameter_sources", {}), "country": job["country_source"],
        }}
        output_path = Path(job["output"])
        _ensure_output_safe(output_path, {Path(p) for p in job["protected_paths"]}, job["overwrite"])
        write_json_atomic(output_path, report, overwrite=job["overwrite"])
        completeness = report.get("completeness", {})
        unavailable = completeness.get("unavailable_cells", [])
        partial = bool(unavailable) or completeness.get("status") == "partial"
        return {"input": job["input"], "relative_input": job["relative_input"], "output": job["output"],
                "status": "partial" if partial else "ok", "exit_code": 3 if partial and job["require_complete"] else 0,
                "parameters": job["parameters"].as_dict(), "unavailable_cells": unavailable,
                "country_source": job["country_source"],
                "missing_manual_inputs": completeness.get("missing_manual_inputs", []),
                "source_records": report.get("source", {}).get("statistics", {}).get("records")}
    except Exception as exc:
        return _failure(job["input"], job["output"], job["relative_input"], exc)


def _log_result(result):
    if result["status"] == "error":
        print(f"ERROR {result['relative_input']}: {result['error']['message']}", file=sys.stderr)
    else:
        detail = f"; {len(result['unavailable_cells'])} unavailable cells" if result["status"] == "partial" else ""
        print(f"{result['relative_input']} -> {result['output']} ({result['status']}{detail})", file=sys.stderr)


def run(args) -> int:
    source = args.input.resolve()
    if args.jobs < 1:
        raise ConfigurationError("--jobs must be at least 1")
    if not source.exists():
        raise FileNotFoundError(f"Input does not exist: {source}")
    is_batch = source.is_dir()
    if is_batch:
        if args.output_dir is None:
            raise ConfigurationError("Folder input requires --output-dir")
        files = sorted((p for p in (source.rglob("*") if args.recursive else source.iterdir())
                        if p.is_file() and p.suffix.lower() in EXTENSIONS and not p.name.startswith("~$")),
                       key=lambda p: p.relative_to(source).as_posix())
        if not files:
            raise ConfigurationError("No .xlsx or .xlsm workbooks found in the selected folder")
        relative_inputs = [p.relative_to(source).as_posix() for p in files]
    else:
        if args.output is None:
            raise ConfigurationError("Single workbook input requires --output")
        if args.recursive:
            raise ConfigurationError("--recursive is only valid with a folder input")
        if source.suffix.lower() not in EXTENSIONS:
            raise ConfigurationError("Supported input formats are .xlsx and .xlsm; .xls/.xlsb are not supported")
        files, relative_inputs = [source], [source.name]
    defaults, command_line, overrides = _configuration(args, relative_inputs)
    protected = {p.resolve() for p in files}
    protected.update(p.resolve() for p in (args.batch_config, args.manual_inputs, args.column_map) if p)
    output_root = args.output_dir.resolve() if is_batch else None
    manifest_path = output_root / "batch_manifest.json" if is_batch else None
    if manifest_path is not None:
        _ensure_output_safe(manifest_path, protected, args.overwrite)
    outputs = [output_root / Path(rel).with_suffix(".json") if is_batch else args.output.resolve() for rel in relative_inputs]
    collisions: dict[Path, list[str]] = {}
    for rel, destination in zip(relative_inputs, outputs):
        collisions.setdefault(destination.resolve(), []).append(rel)
    results, jobs = [], []
    for input_path, relative_input, output_path in zip(files, relative_inputs, outputs):
        try:
            if len(collisions[output_path.resolve()]) > 1:
                raise ConfigurationError("Multiple input filenames map to the same output: " + ", ".join(collisions[output_path.resolve()]))
            if manifest_path is not None and output_path.resolve() == manifest_path.resolve():
                raise ConfigurationError("Output name batch_manifest.json is reserved for the batch summary")
            jobs.append(_make_job(input_path, output_path, relative_input, args,
                                  (defaults, command_line, overrides.get(relative_input, {})), protected))
        except Exception as exc:
            result = _failure(input_path, output_path, relative_input, exc)
            results.append(result)
            _log_result(result)
    if args.jobs == 1 or not is_batch or len(jobs) <= 1:
        for job in jobs:
            result = _run_job(job)
            results.append(result)
            _log_result(result)
    elif jobs:
        try:
            with ProcessPoolExecutor(max_workers=args.jobs) as pool:
                future_jobs = {pool.submit(_run_job, job): job for job in jobs}
                for future in as_completed(future_jobs):
                    job = future_jobs[future]
                    try:
                        result = future.result()
                    except Exception as exc:
                        result = _failure(job["input"], job["output"], job["relative_input"], exc)
                    results.append(result)
                    _log_result(result)
        except Exception as exc:
            completed = {r["relative_input"] for r in results}
            for job in jobs:
                if job["relative_input"] not in completed:
                    result = _failure(job["input"], job["output"], job["relative_input"], exc)
                    results.append(result)
                    _log_result(result)
    results.sort(key=lambda item: item["relative_input"])
    exit_code = 2 if any(r["exit_code"] == 2 for r in results) else (3 if any(r["exit_code"] == 3 for r in results) else 0)
    if is_batch:
        summary = {"total": len(results), "ok": sum(r["status"] == "ok" for r in results),
                   "partial": sum(r["status"] == "partial" for r in results),
                   "errors": sum(r["status"] == "error" for r in results)}
        manifest = {"schema_version": "1.0", "input_directory": str(source),
                    "output_directory": str(output_root), "recursive": args.recursive,
                    "country_from_filename": args.country_from_filename,
                    "jobs": args.jobs, "require_complete": args.require_complete,
                    "exit_code": exit_code, "summary": summary, "files": results}
        # Recheck immediately before publication, including protected parameter files.
        _ensure_output_safe(manifest_path, protected, args.overwrite)
        write_json_atomic(manifest_path, manifest, overwrite=args.overwrite)
        print(json.dumps({"manifest": str(manifest_path), "summary": summary, "exit_code": exit_code}))
    elif results:
        print(json.dumps(results[0], ensure_ascii=False))
    return exit_code


def main(argv=None) -> int:
    parser = make_parser()
    args = parser.parse_args(argv)
    try:
        return run(args)
    except (Exception,) as exc:
        print(f"ERROR: {type(exc).__name__}: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
