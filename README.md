# Positive-balance KPI reports — version 3.0.0

Process a quarter's **`base`** and **`non_base`** folders into one consistent
JSON file. Base-driven KPIs are calculated from Base records. Independent KPIs
are extracted from their reported cells. Every report has the same six section
IDs, while source-specific categories, periods, units and additional tables
remain visible.

## 1. Start here

Requirements: **Python 3.10+** and **`openpyxl>=3.1.5,<4`**. Excel and Office
automation are not needed to run the converter. Extract this release into a new
folder, open a terminal there, and run these single-line commands:

```console
python -m pip install -r requirements.txt
python run_reports.py input/Q2_2026
```

First put your workbooks in the supplied empty input subfolders:

| Folder | Supplied files / countries |
|---|---|
| `input/Q2_2026/base/` | `AUSTRIA(1).xlsx`, `BELGIUM(2).xlsx`, `FRANCE.xlsx`, `GERMANY.xlsx`, `NORDICS(1).xlsx`, `SPAIN.xlsx` |
| `input/Q2_2026/base/` | Portugal and UK, when available; placement is based on your confirmation that their KPIs use Base. |
| `input/Q2_2026/non_base/` | `ITALY.xlsx`, `RCS(2).xlsx` (South Africa), `ROMANIA(1).xlsx` |

**Austria is hybrid:** KPI_1/KPI_2 are calculated from Base, and its manually
reported KPI_3 is extracted directly. Keep Austria's full workbook in `base`.
Nordics contains the consolidated report plus Denmark, Sweden and Norway.

The folders select the intended processing route. The program checks actual
formula dependencies and rejects a conflicting placement. Merely having a
sheet named Base does not establish that the KPI results depend on it.
Filenames are unrestricted; country labels come from report metadata or
explicit configuration, not from assumptions about the filename.

The default output is:

- `output/Q2_2026/reports.json`: all successfully processed reports in one file,
  plus the batch summary and file errors.
- `output/Q2_2026/manifest.json`: processing status, source mode, currency,
  dates and issues for each input.

Original customer workbooks are not bundled with the code. Processing does
not edit or recalculate the input Excel files.

## 2. Configuration for the reporting period

The runner reads `input/Q2_2026/config.json` automatically. Its main settings are:

```json
{
  "schema_version": "3.0",
  "defaults": {
    "reporting_date": "2026-06-30",
    "stock_year": 2026,
    "amount_unit": "units",
    "workbook_parameters": true,
    "workbook_manual_inputs": true
  },
  "files": {}
}
```

This explicitly selects June 30, 2026, stock year 2026, and raw amounts in units.
`workbook_parameters: true` allows existing country/currency metadata and
reported Nordics FX inputs to be read from the workbook. Conflicting configured
reporting dates, stock years or currencies fail visibly. The folder name is not a date rule.

`workbook_manual_inputs: true` allows actual **literal** historical/manual inputs
in the workbook to be used, with source-cell provenance. A formula cache is not
accepted as a manual input. Missing inputs remain unavailable; a reported
literal zero is different from a missing value.

For another quarter, copy the folder structure and update its configuration.
Use `files` only when a file needs an override. Keys are exact paths relative
to `Q2_2026`, such as `base/BELGIUM(2).xlsx`, using `/` separators. Each entry
may specify metadata, a profile, manual inputs, FX rates or header mappings.
See the complete Base-only example below and the examples directory.

Per-file settings override defaults; manual-input, FX and column-map
objects merge. Configured manual values, including null, override reported
manual literals. Unused file keys are rejected unless intentionally listed in
`expected_files`. For Base calculations, replace missing manual values only
with verified amounts. Independent KPI sheets are extracted as reported.

The supplied configuration's optional `expected_files` list tracks Portugal
and UK as not yet supplied. It is an exact-path checklist, not a country
detector. Update or remove those entries if your filenames differ.

## 3. Useful command options

```console
python run_reports.py input/Q2_2026 --jobs 2
python run_reports.py input/Q2_2026 --output-dir reports/Q2_2026 --individual-files
python run_reports.py input/Q2_2026 --overwrite --require-complete
python run_reports.py input/Q2_2026 --config my_config.json
```

| Option | Behavior |
|---|---|
| `--jobs 2` | Process two files concurrently; default is one worker. |
| `--output-dir PATH` | Choose an output folder outside the input folder. |
| `--individual-files` | Also save one JSON per source, preserving `base`/`non_base` and nested paths. |
| `--overwrite` | Explicitly replace existing output files. |
| `--require-complete` | Save results, but return exit code 3 when reports are partial. |
| `--config PATH` | Use a configuration file other than the input folder's `config.json`. |

Nested input folders are searched automatically. Excel lock files beginning
`~$` are ignored. One corrupt or unsupported workbook does not stop the valid
files; its error appears in the combined output and manifest. Input files and
configuration files are protected from output replacement. Individual-output
filename collisions are rejected.

| Exit code | Meaning |
|---|---|
| `0` | Processing succeeded; partial reports are allowed by default. |
| `2` | Configuration, input, processing or output error; inspect the manifest when written. |
| `3` | Files were processed and JSON saved, but `--require-complete` found partial results. |

Processing errors take precedence over partial-report status.

## 4. How calculation rules are selected

For a full standard workbook in `base`, the program compares its formulas,
labels and formats with the bundled audited country profiles. A matching
profile is selected automatically. The Nordics layout has its own audited
calculator covering its 12 KPI sheets and EUR/local-currency relationships.

If a full standard workbook does not match an audited profile, the program
compiles its actual supported KPI formulas and labels. It does not substitute
Belgium's calculations based on a country filename. Such a newly compiled
profile is explicitly marked **not independently validated**. Unsupported
formulas, dependencies or layouts fail visibly.

Portugal and UK were not supplied, so their exact formulas have not been
verified. Full standard-template workbooks can be inspected and compiled when
added. Their placement in `base` does not assert that they match any supplied
country's rules. Review the resulting profile/validation status and any errors.

### Files containing only Base

A Base-only file cannot reveal its original KPI formulas, reporting metadata,
manual inputs or currency. Set an explicit profile and the missing parameters
in configuration. See `examples/base_only_config.example.json`.

Bundled standard profiles are `belgium`, `france`, `germany`, `spain` and
`austria`; `nordics` selects the separate Nordic calculator. For example:

```json
{
  "defaults": {
    "reporting_date": "2026-06-30",
    "stock_year": 2026,
    "amount_unit": "units"
  },
  "files": {
    "base/BELGIUM.xlsx": {
      "profile": "belgium",
      "country": "Belgium",
      "currency": "EUR",
      "manual_inputs": {
        "KPI_2!C20": null,
        "KPI_2!D20": null,
        "KPI_2!E20": null,
        "KPI_2!G34": null
      }
    }
  }
}
```

Use the profile that actually defines that file's report. Austria's independent
KPI_3 cannot be reconstructed from Base alone without explicit manual values.
A Base-only Nordics file also needs explicit `fx_rates` for SEK, DKK and NOK,
expressed as EUR per local-currency unit, plus any required historical inputs.
The example configuration's rates apply only to the supplied June 2026 report.

### Freeze a new standard template for later Base-only use

When the full UK or Portugal reference is available locally, preserve its
supported rules before removing KPI/support sheets:

```console
python freeze_profile.py "UK_full_reference.xlsx" --output "profiles/uk.json"
```

The resulting JSON stores formula rules, labels and input requirements. Saved
formula answers do not supply later calculations. Review and validate the new
business definitions; freezing rules does not make an unaudited template an
audited one. Unsupported templates fail instead of producing guessed rules.

In the quarter configuration, set that input's `profile` to
`../../profiles/uk.json`, and supply its verified country, currency and other
missing inputs. Relative profile paths resolve from the configuration file's
directory. Future conversions can then run with only Base and these explicit
inputs. `freeze_profile.py --overwrite` explicitly replaces a previous profile.

## 5. The common JSON structure

Each item in `reports` has entity/date/currency metadata, `source`, `quality`,
`kpis`, `additional_reports`, `additional_sections`, `source_sheets` and
`calculation_helpers`. The complete schema is `schema/reports.schema.json`;
`examples/reports_Q2_2026.json` contains the results for all nine supplied files.
The six canonical section IDs are always present:

| KPI | Section IDs |
|---|---|
| KPI_1 | `stock_amount`, `stock_contract_count` |
| KPI_2 | `efficiency_by_vintage`, `efficiency_by_month` |
| KPI_3 | `balances_by_amount`, `balances_by_positive_balance_date` |

Sections contain original titles/labels, columns, rows, periods and values.
Numeric values carry count/amount/ratio units and source addresses. Ratios keep
their fractional value and `percentage_value`; numeric 0.25 means 25%.
`source_method` distinguishes Base calculations, direct formula caches,
reported literals and explicit inputs. Missing/error results remain null with
status/reason metadata. Structural blanks and textual placeholders remain
`not_reported`; zero is preserved as a value.

`source_sheets` retains every source report cell, including formulas, original
labels, extra notes, number formats, merges, and available comments. On
calculated sheets it holds recalculated values; the original formula and
source metadata remain traceable. It does not export customer-level Base rows.
`calculation_helpers` retains resolved date/FX helper values and their rules,
including when the input contains only Base.

Nordics' Denmark/Sweden/Norway reports remain in `additional_reports`, with
local currency and additional EUR stock tables. Romania's prior snapshot is
another additional report. Italy's supporting tables and Romania's products,
previous-year balance and annual regularisation are retained separately.
No cross-country, cross-currency or current/prior grand total is invented.

## 6. Source differences and data quality

- **Germany:** six amount bands and distinct formulas are preserved. Text-date
  Base cells remain text for Excel-compatible criteria; they are flagged and
  excluded from date comparisons, while eligible amount-only results retain them.
- **Austria:** independent KPI_3 literals, dash placeholders and differing
  reported totals are preserved. Their values do not become inferred Base results.
- **Romania:** equivalent current/prior amount/date distributions map to KPI_3.
  KPI_1/KPI_2 remain `not_reported`, making the standard report partial.
- **RCS:** amount units are ZAR. Conflicting original EUR/€ descriptions remain
  visible with a warning; the program does not silently convert the amounts.
- **Nordics:** original country/status definitions, conversion formulas,
  rounding and fixed row ranges are preserved, including documented inconsistencies.

The common structure does not make different populations, amount bands,
vintages or category meanings identical. Compare original labels and source
formulas before combining results. The audited calculations retain unusual
boundaries and manual exceptions rather than silently repairing them.

Direct extraction uses values last saved by Excel. Cache freshness is unknown;
a missing cache is unavailable, and a saved Excel error retains its error code.
If a source formula has no saved result, recalculate and save the workbook in
Excel before rerunning, when its inputs are available. The program never opens
external links or executes macros. Validated Base calculations do not use saved
KPI answers as substitutes for recomputing from Base.

Standard Base profiles detect variable header positions and reordered required
fields; `header_row` and `column_map` overrides resolve explicit variants.
French-formatted amounts use Decimal parsing. Dates preserve times and original
Excel types; typed errors are flagged. Missing manual inputs and division by
zero propagate nulls. Original deleted rows cannot be recovered.

## 7. Validation, installation alternatives and compatibility

See [AUDIT.md](AUDIT.md) for country rules and [VALIDATION.md](VALIDATION.md) for
reference, Base-only, direct extraction, hybrid, batch and packaging evidence.
The tests use synthetic fixtures as well as separately documented source checks:

```console
python -m unittest discover -s tests -v
```

Compare a generated batch with the saved source reporting cells using the
independent validator:

```console
python tools/validate_mixed.py input/Q2_2026 --reports output/Q2_2026/reports.json --output validation/mixed_reference_validation.json
```

This verifies retained formulas, labels, formats, saved values and normalized
metrics. If conversion used `--config`, pass the same option to the validator.
It does not certify that Excel's saved caches are fresh. Historical
v2 examples and validation evidence are kept separately under `legacy_v2`.

The converter streams Base rows and aggregates by configured boundaries.
Shared strings/workbook metadata can still consume memory, and parallel workers
multiply per-file overhead. `.xlsx` and `.xlsm` are supported; legacy `.xls`,
`.xlsb`, encrypted files and arbitrary Excel formula execution are not supported.

You can install the supplied wheel and run the module instead of the script:

```console
python -m pip install dist/positive_balance_kpi-3.0.0-py3-none-any.whl
python -m positive_balance_kpi.mixed input/Q2_2026
```

The earlier `convert_kpis.py` interface remains available for existing v2
single-template Base-only workflows. Use `run_reports.py` for the upgraded
mixed-folder workflow, country-specific profiles and uniform schema 3.0.
