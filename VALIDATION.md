# Validation results — version 3.0.0

The multi-country release was checked against **all nine supplied workbooks**,
then separately against genuine Base-only copies for the five standard profiles
and the twelve-sheet Nordic profile. Source workbooks were not modified.
The reference batch produced **five complete reports, four partial reports and
zero processing failures**. Independent comparison found **zero unexpected
differences**. A partial report can pass validation when it accurately identifies
missing information or a source error.

The exact source filenames, SHA-256 identities, classification evidence and
country-specific formula findings are in `AUDIT.md` and
`validation/country_classification.json`. Portugal and UK were not supplied;
neither country is included in the nine-file validation claim.

## 1. Independent comparison of the finished JSON

`tools/validate_mixed.py` opens the original workbooks using independent
openpyxl formula and saved-value views. It imports no production reader or
calculation engine and reads no customer records from Base. It checks every
original nonempty reporting cell against `source_sheets`, then every normalized
metric against its retained source cell. The checks include formulas, literals,
number formats, source addresses, units, percentages and required section IDs.

| Check | Result |
|---|---:|
| Supplied files validated | 9/9 |
| Worksheets in this comparison | 36 |
| Original nonempty cells retained | 4,393/4,393 |
| Original formula texts retained | 2,655/2,655 |
| Original literal metadata retained | 1,738/1,738 |
| Original number formats retained | 4,393/4,393 |
| Values matching saved source values | 4,379 |
| Original formula cells unavailable through missing history | 3 |
| Original cells represented as explicit source-error nulls | 11 |
| Normalized metric positions checked and matched | 3,928/3,928 |
| Unexpected differences / validation errors | 0 / 0 |

The value comparison accounts for every original cell:
**4,379 matches + 3 missing-history dependencies + 11 source-error nulls = 4,393**.
The three added blank-history placeholders at Belgium KPI_2 C20:E20 are outside
that original-cell total. Its C21:E21 depend on those missing inputs and remain
unavailable even where Excel had saved a number. The sources contain twelve
Excel errors overall; Belgium C21 is counted under its missing-history dependency,
so it is not also counted among the eleven source-error nulls.

The normalized-position count includes expected blank, merged or textual
positions; it is not a count of distinct numeric business measures. For example,
972 blank positions are explicitly not reported, and Austria's four dash
placeholders remain absent numeric values with their original text retained.
Romania's eight absent sections across its current and prior-period reports
remain explicitly not reported.

Numeric comparisons accept a difference no larger than the greater of **1e-7
absolute** and **1e-12 relative**, using the larger absolute operand for the
relative term. Text, formula text, statuses and metadata are checked separately;
the numeric tolerance does not excuse a missing cell, changed rule or wrong unit.

### Per-workbook comparison and batch status

| Workbook | Original cells | Formulas | Saved-value matches | Expected unavailable original cells | Batch status |
|---|---:|---:|---:|---:|---|
| Austria | 305 | 167 | 305 | 0 | complete, hybrid |
| Belgium | 301 | 201 | 296 | 3 history dependencies + 2 errors | partial |
| France | 306 | 201 | 300 | 6 errors | partial |
| Germany | 308 | 204 | 308 | 0 | complete |
| Nordics | 1,959 | 1,443 | 1,959 | 0 | complete |
| Spain | 307 | 202 | 304 | 3 errors | partial |
| Italy | 477 | 197 | 477 | 0 | complete |
| RCS / South Africa | 294 | 24 | 294 | 0 | complete |
| Romania, all three alternative sheets | 136 | 16 | 136 | 0; KPI_1/KPI_2 absent | partial |
| **Total** | **4,393** | **2,655** | **4,379** | **14** | **5 complete / 4 partial** |

“Complete” describes availability under the source's definitions. It does not
certify the economic correctness of source formulas or resolve anomalies such as
Austria's 0.29 total difference, RCS's currency labels, or Norway's local-currency
formula inside an EUR-labeled section. Those findings remain visible as issues.

## 2. Why the coverage totals differ

These checks have deliberately different scopes and must not be added together:

| Evidence scope | Coverage |
|---|---|
| Audited reporting tables | 34 sheets, 4,362 cells, 2,655 formulas; includes only Romania's Quantitative follow up among its three sheets. |
| Finished-JSON independent comparison | 36 sheets, 4,393 cells, 2,655 formulas; additionally includes Romania's 31 descriptive cells in Project monitoring and Planning. |
| Complete non-Base reader inventory | 4,936 cells, 2,880 formulas; additionally includes all date/parameter helpers. |
| Earlier physical-range mapping check | All 4,936 source cells retained; 2,652 audited numeric/error positions mapped. |
| Final normalized-JSON comparison | 3,928 metric positions, including repeated report views and explicit blank positions. |

The independent reader comparison checks every original non-Base value,
formula and number format. The mapping check also tests unique row/column IDs,
distinct vintage labels, extra tables, Nordic child reports and Romania's prior
period. JSON Schema validation passed for the nine main reports and four
additional reports using `schema/reports.schema.json`, Draft 2020-12.

## 3. Calculation profiles and actual Base-only files

### Five standard profiles

The profile-level comparison calculates from Base using explicit parameters and
only the reference's actual numeric manual literals supplied as inputs. It also
checks derived date helpers and added manual-input slots, so these counts differ
from the reporting-only table above.

| Profile | Available cell values matching | Expected source errors | Unavailable cells/placeholders | Differences |
|---|---:|---:|---:|---:|
| Belgium | 338 | 2 | 6 | 0 |
| France | 342 | 6 | 0 | 0 |
| Spain | 346 | 3 | 0 | 0 |
| Germany | 350 | 0 | 0 | 0 |
| Austria | 343 | 0 | 4 dash placeholders | 0 |

Austria's standalone calculator requires manual KPI_3 inputs; the full-workbook
batch instead extracts its independent KPI_3 directly. Belgium's missing history
is never replaced by the reference's implicit blank-as-zero arithmetic.

For each profile, a separate XLSX was created containing **only Base**, with the
original worksheet bytes preserved and all defined names removed. Full-workbook
and Base-only calculator runs with the same explicit parameters and no manual
inputs produced identical serialized cells, statistics, issues and completeness.
All **35 assertions, seven for each profile**, passed. These checks deliberately
retain unavailable manual values instead of filling them from the removed KPIs.
Temporary Base-only copies contain original records and are excluded from the
distributed project.

### Nordics

The separate Nordic calculation matched **all 1,443 KPI formulas and 516 KPI
literals**, covering all **1,959 nonempty cells in twelve KPI sheets**. The test
explicitly supplied the seventeen historical/manual values and three
reporting-date FX rates. No reference zero or FX rate becomes an implicit
runtime default.

A genuine Nordic Base-only copy, with unchanged Base XML and no defined names,
produced identical twelve-sheet results, derived helpers, issues and statistics.
The runtime read only Base. Tests also exercise missing manual inputs, missing
FX, blank-only KPI_3 selection, the repeated March authority-refund formula,
January/year-end boundaries, and the original fixed physical row ranges.

## 4. Automated and adversarial checks

The full standard-library `unittest` suite passed **159 tests in 4.689 seconds**.
The transcript is recorded in `validation/tests_v3.txt`; earlier release
transcripts are retained separately under `validation/legacy_v2`.

Coverage includes variable/reordered headers, French numeric strings, Excel date
epochs, native versus text dates, blank/error dates, duplicate contracts, negative
and zero amounts, status case and whitespace, source formula boundaries,
missing inputs versus explicit zero, dependency classification, hybrid routing,
cached-value extraction, format retention, normalization and additional tables.
Germany's 491 text dates remain excluded from numeric date criteria, and its
11,136 optional-only rows are excluded without discarding business records.

Folder integration tests check wrong placement, Base-only profile requirements,
metadata conflicts, formula caches ignored by Base calculations, corrupt-file
isolation, nested relative paths, multiple workers, output protection, invalid
configuration keys, filename collisions and strict partial-result exit codes.
Automatic profile tests compile actual supported formulas, reject unsupported
business dependencies and demonstrate that false KPI caches are not inputs.

The independent validator was itself checked with **17 adversarial/scenario
checks**, recorded in `validation/validator_mutation_checks.json`. Deliberately
removed cells, changed formulas/amounts/formats, wrong normalized values/addresses,
incorrect Norway currency, arbitrary nulls, missing-input propagation failures,
overwritten hybrid metrics, errors replaced by zero and missing sections were
all detected. Further checks cover French numeric/percent strings, placeholders,
all seventeen missing Nordic manual inputs and their 41 affected cells, nonzero
failure exit status, capped diagnostics and optional complete cell details.
Five additional configuration checks in `validation/validator_config_verification.json`
confirm that the validator's `--config` selects the same effective configuration
as conversion, including a conflicting default config, relative config paths,
input-relative expected files and rejection of a missing explicit config.

## 5. Large-input checks

Both benchmarks use synthetic Base-only XLSX files and calculate the complete
profile, without Excel or source customer records:

| Profile / fixture | Rows | Observed seconds | Peak process RSS |
|---|---:|---:|---:|
| France; 50,000 blank and 50,000 Refund_A statuses | 100,000 | 3.093 | 44.77 MiB |
| Nordics; three countries, alternating blank/CSR | 100,000 | 4.815 | 50.09 MiB |

The France fixture returns count 100,000 and amount 10,000,000 in both KPI_1
and KPI_3. The Nordic test deliberately demonstrates the source's mixed range
rules: its bounded KPI_1 B14 returns 16,634 while unbounded B13 and B23 return
100,000. Blank-only KPI_3 returns 50,000. These differences are preserved and
flagged; reading all rows does not justify expanding a formula's literal range.

Measurements were on Python 3.12.14/Linux and include fixture/import effects in
peak memory. They are observations, not performance guarantees. Distinct dates,
amounts and shared strings can increase time and memory on real workbooks.

## 6. Reproducing the checks

Run from the extracted project directory, after installing `requirements.txt`:

```console
python -m unittest discover -s tests -v
python run_reports.py input/Q2_2026 --output-dir output/Q2_2026
python tools/validate_mixed.py input/Q2_2026 --reports output/Q2_2026/reports.json --output validation/mixed_reference_validation.json
```

Use the original full workbooks in `base`/`non_base` and the supplied quarter
configuration. Add `--overwrite` to the runner only when replacing existing
outputs intentionally. The validator returns **0 for passed, 1 for failed**;
it still writes its evidence on failure. `--include-cell-details` records every
reporting-cell comparison without reading or exporting Base records.
`--max-differences` limits detailed diagnostics while preserving total counts.
If the conversion used `--config PATH`, pass the same option to the validator.

Reference comparison requires the full reporting sheets and their saved values.
A Base-only file cannot provide the expected KPI values for this comparison;
its independence is tested separately as described above. For a changed dataset,
recalculate/save the original workbook in Excel before expecting its saved KPI
results to agree with newly calculated Base results.

## 7. Evidence, distribution and limits

Current evidence is under `validation/`:

- `mixed_reference_validation.json` and `validator_mutation_checks.json`:
  independent final-output comparison and checks of the validator.
- `validator_config_verification.json`: five alternate-configuration checks.
- `mixed_batch_manifest.json` and `schema_verification.json`: nine-file run,
  explicit missing Portugal/UK entries and JSON structure verification.
- `country_classification.json`, `workbook_reader_verification.json` and
  `unified_mapping_verification.json`: source identities, full non-Base coverage
  and physical-range mapping checks.
- `profile_validation.json` and `profile_base_only_verification.json`:
  five-profile saved-value comparison and genuine Base-only equivalence.
- `nordics_reference_validation.json`: all twelve Nordic KPI sheets and the
  Nordic Base-only comparison, including the explicit manual/FX inputs.
- `tests_v3.txt`, `large_dataset_v3.json` and `nordics_large_dataset.json`:
  regression transcript and synthetic performance results.
- `package_check.json`: release-specific wheel/resource and execution checks;
  its version field identifies the release being verified.

The **3.0.0 wheel passed all ten package checks**, with no missing modules or
rule resources. An isolated Python process outside the source project imported
the wheel itself, loaded all five standard profiles, calculated the actual
Belgium and Nordic Base-only copies, retained the three Nordic child reports
and resolved helpers, and extracted RCS directly without reading Base.

Historical v2 evidence and examples are under `validation/legacy_v2` and
`examples/legacy_v2`. Their earlier source totals, timings and package checks
are not claims about the new multi-country workbooks.

**Native Excel recalculation was not performed.** Agreement with saved results
does not prove cache freshness or validate the business meaning of a source
formula. Deleted Base records cannot be reconstructed; a truncated file can
change totals and disagree with stale saved KPIs. Source inconsistencies and
Nordic fixed bounds are preserved, not repaired. Uniform sections do not make
country-specific populations or currencies interchangeable. Base-only inputs
still require the audited rules plus explicit missing metadata/manual/FX values.
Portugal/UK automatic compilation is supported for recognized standard grammar,
but their absent files and country-specific calculations remain unvalidated.
