# Changes

## 3.0.0 — mixed-source, multi-country folder reports

- Added `run_reports.py` for quarter folders containing `base/` and `non_base/`.
  One run writes uniform `reports.json` and a processing manifest; optional
  individual reports preserve nested relative paths. Multiple workers,
  per-file error isolation, explicit overwrites and strict completeness are
  supported.
- Classify each workbook from actual formula dependencies, including helper
  cells and defined names. Base presence alone does not determine the route.
  Austria is hybrid: calculate KPI_1/KPI_2 from Base and retain its independent
  KPI_3 directly. Conflicting folder placement fails visibly.
- Added separate audited Base profiles for Belgium, France, Germany, Spain and
  Austria. Preserve their actual status categories, first-band conditions,
  date boundaries, manual inputs and layouts, including Germany's six bands.
  Preserve native Excel versus text dates and report optional-only source rows.
- Added the twelve-sheet Nordic calculator: EUR aggregate, Denmark/DKK,
  Sweden/SEK, Norway/NOK, additional EUR sections, eight without-refund
  categories, explicit FX and historical inputs. Preserve and flag the original
  fixed row ranges, repeated-month formulas, boundary overlaps and currency
  conflicts.
- Added direct extraction of original literals and saved formula values for
  Italy and RCS/South Africa, preserving extra/hidden tables, notes, errors and
  unavailable caches. Map Romania's alternative current/prior-period report to
  equivalent KPI_3 sections; retain products and annual regularisation while
  marking its absent KPI_1/KPI_2 explicitly not reported.
- Added one versioned JSON schema with the same six core section identifiers
  across source modes. Retain descriptions, labels, dates, units, percentages,
  source formulas, addresses, formats, original text and additional sections.
  Shared section IDs do not change a country's business definitions or currency.
- Added explicit `workbook_parameters` and `workbook_manual_inputs` options.
  Opted-in current-workbook literals can supply metadata/manual values with
  provenance. Formula caches never substitute for Base calculations or missing
  manual inputs. Blanks, dashes, source errors and zeros remain distinct.
- Added automatic compilation of supported standard-template formulas for
  full workbooks not matching an audited profile. Portugal and UK were not
  supplied, so their formulas remain unvalidated. Unsupported layouts or
  dependencies fail; a Base-only file still needs a named audited profile.
- Added formula/structure checks to detect drift in audited templates and
  configuration checks for conflicting dates/currencies, unknown options,
  unused file overrides and output collisions. Country filenames do not select
  an assumed calculation template.
- Validated all nine supplied files: five complete, four partial, zero failures.
  An independent final-output comparison retains all 4,393 original cells and
  checks all 3,928 normalized metric positions with zero unexpected differences.
  Separate checks cover all 4,936 non-Base source cells and actual Base-only
  copies for all five standard profiles plus Nordics.
- Added the independent `tools/validate_mixed.py` command, adversarial validator
  checks, JSON Schema verification, regression tests and two 100,000-row
  synthetic checks. `VALIDATION.md` defines their distinct scopes and limits;
  `AUDIT.md` documents the original source rules and inconsistencies.

Use the new folder runner for the multi-country workflow. The generic
`positive_balance_kpi` package name is retained; no country-named package is
introduced. Earlier single-template commands remain available for the legacy
v2 workflow and do not replace the new source-aware folder runner. Historical
v2 evidence/examples are separated under `validation/legacy_v2` and
`examples/legacy_v2`.

## 2.0.0 — authoritative Q2 structure and generic distribution

- Adopted `BELGIUM_Q2.xlsx` as the audited reference, including its ten-column
  Base structure, preserved KPI layout, source formulas and provenance digest.
  Runtime still requires only Base and explicit reporting parameters.
- Updated all 30 KPI_3 detail formulas to add the `Refund_A` population to the
  empty-status population, for both amount and date breakdowns. Preserved
  D6's missing positive lower bound and all other original boundary quirks.
- Changed KPI_3 structured section IDs to `balances_by_amount` and
  `balances_by_positive_balance_date`. Status metadata explicitly describes
  the two-category union; this population can differ from KPI_2 remaining stock.
- Removed the old country-specific package, console command and API aliases.
  Use `python convert_kpis.py`, `python -m positive_balance_kpi`, or the installed
  `positive-balance-kpi` command. The Python API is `positive_balance_kpi`.
- Updated the rule-template identifier to `positive-balance-reference-v2`.
  The new example reporting date is 2026-06-30. It remains an explicit input,
  never a hardcoded runtime default or an inference from the filename.
- Retained generic single-file and folder processing, opt-in exact filename
  country labels, per-file metadata, explicit currency/scale, streaming parsing,
  Decimal calculations, and manual/historical dependency reporting.
- Retained the four unavailable manual/history inputs. G34 corresponds to
  February 2026 at the new example date; the program does not infer a formula
  or a zero for that manually populated reference cell.
- Revalidated all 229 reference formulas and all available production outputs,
  verified an actual Base-only workbook, added targeted Refund_A cases and
  generic entry-point coverage, and passed 71 tests. Refreshed the complete
  sample JSON, batch evidence and mixed-status 100,000-row benchmark.

This is a breaking template/package update: use the general module and the
new KPI_3 section IDs. Country filenames do not select different calculations;
the bundled rules apply the same audited template to every input file.

## Earlier releases

Versions 1.0 and 1.1 were developed against the earlier reference workbook.
Version 1.1 introduced the general module and opt-in filename country labels.
Version 2.0 supersedes their calculation template, sample outputs and
country-specific compatibility aliases. Earlier validation claims are not
presented as evidence for the new workbook.
