"""Freeze supported KPI formula rules for later use with Base-only workbooks."""
import argparse
from pathlib import Path
import sys

from positive_balance_kpi.cli import write_json_atomic
from positive_balance_kpi.profiles import compile_profile


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('reference', type=Path, help='Full workbook with Base and supported standard KPI sheets')
    parser.add_argument('--output', type=Path, required=True, help='Frozen rule JSON; never stores cached KPI answers')
    parser.add_argument('--overwrite', action='store_true')
    args = parser.parse_args(argv)
    try:
        if args.output.resolve() == args.reference.resolve():
            raise ValueError('Output must not overwrite the source workbook')
        rules = compile_profile(args.reference)
        write_json_atomic(args.output, rules, overwrite=args.overwrite)
        print(f'{args.output}: rules compiled; review/validate this template before relying on its business definitions')
        return 0
    except Exception as exc:
        print(f'ERROR: {type(exc).__name__}: {exc}', file=sys.stderr)
        return 2


if __name__ == '__main__':
    raise SystemExit(main())
