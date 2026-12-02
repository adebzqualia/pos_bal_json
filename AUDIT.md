# Multi-country KPI audit — version 3

This audit covers the nine supplied workbooks. The earlier Belgium-only reference is superseded for the new folder workflow. Original workbooks were inspected without modification. A common JSON structure preserves each source's definitions; it does not make different populations, currencies or periods economically equivalent.

## 1. Folder assignment and source authority

Create a quarter folder such as `Q2_2026`, with **`base`** and **`non_base`** beneath it. The folder name organizes inputs; it does not impose a quarter-only or reporting-date filter.

| Workbook/entity | Subfolder | Verified processing rule |
|---|---|---|
| `AUSTRIA(1).xlsx` / Austria | `base` | Hybrid: calculate KPI_1/KPI_2 from Base; extract independently populated KPI_3. |
| `BELGIUM(2).xlsx` / Belgium | `base` | Calculate all three KPI sheets from Base using Belgium's actual rules. |
| `FRANCE.xlsx` / France | `base` | Calculate all three using France's distinct rules. |
| `GERMANY.xlsx` / Germany | `base` | Calculate all three, including its six-band KPI_3. |
| `NORDICS(1).xlsx` / Nordics | `base` | Calculate all twelve KPI sheets: aggregate plus Denmark, Sweden and Norway. |
| `SPAIN.xlsx` / Spain | `base` | Calculate all three using Spain's distinct rules. |
| `ITALY.xlsx` / Italy | `non_base` | No Base; extract the reported KPI sheets and their additional tables. |
| `RCS(2).xlsx` / South Africa | `non_base` | No Base; extract the reported KPI sheets. Country is explicitly South Africa. |
| `ROMANIA(1).xlsx` / Romania | `non_base` | No Base or KPI_X sheets; map the alternative `Quantitative follow up` report. |
| Portugal and UK, not supplied | `base` | User-confirmed placement only. Their files and formulas have not been independently validated. |

Classification follows actual formula dependencies, including intermediate cells, support sheets and defined names. A Base sheet's presence is insufficient. Austria is the observed mixed case: KPI_3 has no Base-dependent metric, even though its headings link to KPI_1. It belongs in `base` so its other KPIs are recalculated. A wrongly placed file is rejected rather than processed by the wrong route.

The nine supplied dependency graphs have no unresolved reference tokens. Italy retains an unused legacy external-link package and broken names; none of its actual KPI formulas uses them. Unused broken names in other templates do not become business dependencies.

## 2. Inspection coverage

Every nonempty reporting cell was inspected for its source value/formula, saved result, number format and position. Merged ranges, hidden rows/columns, comments, names and helper dependencies were retained. Raw customer records are excluded from the downloadable code and evidence.

| Workbook | Reporting sheets | Nonempty reporting cells | Reporting formulas | All non-Base cells | All non-Base formulas |
|---|---:|---:|---:|---:|---:|
| Austria | 3 | 305 | 167 | 347 | 195 |
| Belgium | 3 | 301 | 201 | 343 | 229 |
| France | 3 | 306 | 201 | 348 | 229 |
| Germany | 3 | 308 | 204 | 350 | 232 |
| Italy | 3 | 477 | 197 | 477 | 197 |
| Nordics | 12 | 1,959 | 1,443 | 2,250 | 1,500 |
| RCS / South Africa | 3 | 294 | 24 | 336 | 52 |
| Romania | 1 | 105 | 16 | 136 | 16 |
| Spain | 3 | 307 | 202 | 349 | 230 |
| **Total** | **34** | **4,362** | **2,655** | **4,936** | **2,880** |

“Reporting sheets” means KPI_X sheets, including Nordic prefixes, plus Romania's Quantitative follow up. The last two columns additionally include date/parameter helpers and Romania's descriptive Project monitoring/Planning sheets. These are source coverage counts, not counts of unique business measures or claims that all formulas were recalculated by Excel. Added unavailable-input placeholders are not counted as original cells.

`validation/country_classification.json` records exact filenames, hashes, per-sheet dependency counts and these coverage definitions. An independent mapping check retained all **4,936 source cells** and checked **2,652 numeric/error metric positions** against the common sections. Those metric positions are a different scope from the formula counts above.

## 3. Common output and calculation policy

Every report exposes KPI_1 stock, KPI_2 processing efficiency and KPI_3 positive-balance breakdowns through common section identifiers. Original descriptions, row/column labels, source addresses, formulas, periods, units, notes and extra source cells remain available. Country-specific extra sections and Nordic country reports are retained.

A missing KPI stays `not_reported`; a required but unavailable input or calculation stays null with a reason. A textual dash is not silently converted to zero. A zero denominator remains an explicit undefined result. Counts follow the source formulas' row-count definitions, not an invented count of distinct contracts.

Direct extraction retains literal values and saved formula results. Missing caches and Excel errors are explicit, not recalculated from guessed inputs. Saved results can be extracted accurately without proving their freshness; direct reports carry that limitation. Base calculations instead use the actual audited rules and Base values, never KPI caches as business inputs.

The sources do not share one universal “remaining stock” population. Belgium/France/Spain/Germany KPI_3 select blank or Refund_A; Nordic KPI_3 select blank only; Austria/Italy/RCS report their own populated figures. Row labels such as “Without refund (customer not reachable)” and “False positive balance” are preserved even where a template uses the status code Refund_A. Matching section IDs do not authorize relabeling these populations or adding reports together.

## 4. Standard Base profiles: exact differences

The five standard profiles use Amount, Date of positive balance and Decision Status. Contract IDs and optional decision/processing/closure fields do not add filters. Header positions and column order may vary; statuses compare case-insensitively while preserving whitespace. French-formatted amounts are parsed explicitly with Decimal arithmetic.

| Profile | Material source rule differences |
|---|---|
| Belgium | KPI_2 C14 uses **before December 1** of the adjacent vintage year, overlapping its neighbor. KPI_3 C6 requires `>0` and `<=1`, while D6 has only `<=1`. |
| France | KPI_1 B10 amounts start at **1900**, while B18 counts start at **2000**. KPI_2 C14 uses **January 1**; C14:E14 include Refund_A **or Potential Refund_A**. Monthly Refund_A rows do not include Potential Refund_A. KPI_3 C6 has only `<=1`. |
| Spain | KPI_2 C14 uses **January 1**. KPI_3 C6 has only `<=1`. C9's `++` is addition plus unary plus, not a duplicated population. KPI_2 B2 is a text link to the additional entity label BANCO CETELEM. |
| Germany | January 1 boundary; six amount bands, splitting 100–1,000 into **100–500 and 500–1,000**. Amount totals are row12; date detail starts row14 and totals row24. G34 is a real Base formula, not a manual zero. |
| Austria | KPI_1/KPI_2 retain their source rules, including the December boundary. KPI_3 values are manually populated and are directly extracted in the full-workbook hybrid route. |

The first-band count includes zero/negative qualifying amounts in France, Spain and Germany. Belgium's count excludes them, although its first-band amount sum includes them. None of these definitions is silently repaired.

Other preserved standard-template boundaries:

- KPI_1 February ends on February 28 even in leap years.
- Inclusive last-day criteria end at midnight; later times can be excluded.
- Monthly count and amount windows differ; a midmonth report does not truncate every amount measure.
- Rolling flows include the reporting month despite the source “Excluding current period” description.
- Annual stock can include records later than the report date. France actually contains 124 July records after June 30.
- KPI_3 history uses fixed source year labels, not automatically rolling years.
- Old stock has a lower date boundary while old processed amounts may have none.
- Nonblank-status count formulas can include categories that amount formulas do not recognize.
- KPI_2 B31/B36/B37 are merged labels, not missing totals to invent.

### Germany source types and row population

There are 26,526 physically nonempty rows below the header, but 11,136 contain only optional Operation system entries. The reader records and excludes those rows, leaving **15,390 business records**. Of these, **14,899** have native numeric Excel dates and **491** have Excel text dates. The text dates remain excluded from numeric date criteria, while their amounts can still enter amount-only measures.

Converting those strings to dates would change the reference results. The five standard v3 profiles preserve this Excel type distinction and flag text dates. The legacy reader's default parsing behavior remains available to the earlier API; it is not the policy used by these v3 profiles.

### Austria's mixed report

KPI_3 contains **34 manually populated metric cells: 30 numbers and four textual dashes** at C13:D14. With four standard historical/manual KPI_2 slots, the Base-only profile exposes 38 possible manual inputs. It does not derive Austrian KPI_3 from a Belgian status population.

The reported amount-band total D11 is **11,992**, while its detail amounts and the date total D23 give **11,992.29**. This **0.29** difference is preserved and flagged. Direct extraction preserves the four dashes as source placeholders. Base-only conversion cannot recover these manually reported values without explicit inputs.

## 5. Direct and alternative reports

### Italy

The three main KPI tables use familiar coordinates, but KPI_2 also contains a substantial table at **L22:AF37**, with January–December 2025, January–June 2026 and annual totals. It reports incoming balances, residual stock, refunded amounts/counts and completed processing amounts/counts. Historical balance cells Y16:Y19 and AF16:AF19 are also retained, including hidden columns.

C20 is literal zero; D20/E20 are actual formulas. G34 is `=+AA35`, with reported amount 25,496.34. These are available reported values in direct extraction, not missing Belgian inputs. The unused external-link package does not require opening another workbook.

July–December KPI_1 values are unreported blanks. KPI_3's older histories C13:D20 are also blank; only 2025 and 2026 are supplied. C13 in KPI_1 contains a reported zero at a merged-span anchor and is retained. Extra whitespace-only cells remain source content without becoming numeric measures.

### RCS / South Africa

KPI_1 B4 explicitly identifies **South Africa**, and B5 declares **ZAR**. Original EUR/€ titles remain, so the unit-label conflict is flagged. No exchange rate or conversion is invented. Additional explanatory notes in KPI_2 F13:F15 and KPI_3 B25 are preserved.

KPI_3 history is **<2019 and 2019–2026**, with total row22. All 71,052 contracts and approximately 31,178,863.21 ZAR are reported in the first band labeled “0–1 €”; other bands are zero. That allocation and its label cannot be verified without source records. Preserve the reported figures and flag the anomaly rather than redistributing them.

July–December KPI_1 blanks stay unreported. Historical/manual zeros actually present in this direct report remain available zeros. Stored floating-point tails are retained separately from the original display format.

### Romania

Romania has **Project monitoring, Planning and Quantitative follow up**, with no Base or KPI_X sheets. The first two contain descriptive template material. Quantitative follow up provides current **2026-06-30** and previous **2025-12-31** values.

The common schema marks KPI_1 and KPI_2 **not reported**. It maps the equivalent positive-balance amount/date breakdowns into KPI_3, retains the previous period, and also preserves:

- Product breakdowns B6:F10, including blank real-estate/leasing rows.
- Amount bands B12:F17 and date breakdowns B19:F24.
- Remaining-from-Y−1 ratios and their description at G20:H22.
- Annual regularisation counts/amounts at A28:F30, separately scoped to 2026/2025.
- The positive-balance-date definition and legal-approval request text.

Regularisation formulas contain literal divisions `183296.66/5.2438` and `636492/5.0985`. They are preserved as reported formulas; their figures are not substituted for missing stock-efficiency KPIs. EUR amount headers coexist with some Ft-formatted cells; retain/flag that conflict without performing FX conversion.

Current amount-band totals are 5,153 contracts and approximately EUR 48,887.52; previous totals are 6,118 and EUR 56,457.75. Original stored precision is retained.

## 6. Nordics: twelve Base-driven KPI sheets

The aggregate KPI_1/KPI_2/KPI_3 report is in EUR. `DEN_`, `SWE_` and `NOR_` prefixes provide Denmark/DKK, Sweden/SEK and Norway/NOK reports. Child KPI_1 sheets additionally contain separate EUR stock sections. These currencies and overlapping report scopes must not be added together.

Base has **16,634 records**: Denmark 4,952, Sweden 7,539 and Norway 4,143. Used columns are EUR amount B, positive date C, status E, country F and local amount G. EUR amounts in B are already supplied; they are not recomputed from G using the current reporting rate.

The wider template includes four stock vintages, monthly detail for both 2025 and 2026, and eight without-refund subcategories: CSR, Reversed payment, Interests, Fees, Recoveries, Internal transfer, Insurance premium and Correction. These are active source categories, not unknown-status errors.

KPI_3 selects **blank status only**. Local-currency band limits use the inverse reporting-date EUR-per-local-unit rates. Displayed labels can be rounded, but the actual formula criteria are not. June 30 reference rates are SEK **0.09014**, DKK **0.13379** and NOK **0.08841** EUR per local unit, from Parameters B19:D19. Hidden historical rows remain included.

### Nordics formulas preserved and flagged

1. Main KPI_2 C14 uses **before December 1 of the year in D10**, rather than January 1.
2. Child DEN_/SWE_/NOR_KPI_2 G42, the February column, repeats **March helpers E10:F10**. Main KPI_2 G42 is a manual zero. Neither is silently repaired.
3. NOR_KPI_1 B29 sits in the EUR section but sums local-currency **column G**. The unit/source-column conflict remains explicit, even when its current result is zero.
4. NOR_KPI_1 B20, labeled 2024, includes **2025-01-01**. Main KPI_3 C20 also includes the following January 1 while D20 excludes it. Main C21/C22 include December 31 while D21/D22 exclude it; child C21:D22 exclude December 31.
5. Some formulas use fixed physical rows **5:16638**, others entire columns. Appended records can affect one measure and not another. The program preserves these limits and flags excluded records; moving the header does not silently move the literal bounds.
6. Parameter year calendars are fixed at 2018–2026 and the FX lookup calendar at 2025–2026. A new reporting date does not invent future FX or roll the historical definitions.
7. Some year totals sum month cells; others use annual criteria directly. `COUNT(Base!C:C)` remains a numeric-cell count, not a distinct-contract count.

The reference contains no Refund_A rows, so synthetic tests are needed for authority-refund defects. With explicit manual and FX inputs, all **1,443 KPI formulas and 516 KPI literals**, across **1,959 nonempty KPI cells**, matched the supplied workbook. Supporting/helper formulas are outside that specific 1,443 count.

## 7. Runtime inputs and missing information

For a **Base-only** file, use an audited profile and explicit report date, stock year where applicable, country, currency and amount scale. Supply historical/manual values and Nordic reporting-date FX separately. A value absent from Base does not become zero because the old reference contained zero.

For **full workbooks**, `workbook_parameters: true` reads actual reporting metadata. `workbook_manual_inputs: true` accepts actual literal inputs present in the current workbook and records their source addresses. It never uses a formula cache as a manual substitute or fills a blank with zero. Explicit configuration values are also recorded. Report-date/currency conflicts are rejected to prevent a saved report or historical input being relabeled as another period/unit.

Standard historical cells are C20:E20 in KPI_2. G34 is additionally manual in Belgium, France, Spain and Austria, but is formula-driven in Germany. Austria's independent KPI_3 is extracted directly when present. Nordic manual inputs are C28:F28 for each of four scopes, plus main KPI_2 G42; its three FX rates must be available for the reporting date.

Amount scale is explicit (`units` or `thousands`); raw numbers and source band thresholds are not automatically rescaled. The common output preserves original labels alongside declared units. It performs only conversions actually specified by audited formulas, such as Nordic band thresholds; it does not create a common reporting currency.

## 8. Portugal/UK and future template changes

Portugal and UK belong in `base` based on the user's confirmation. No source-specific validation is claimed because their workbooks were not supplied. `profile: "auto"` reads their actual standard-template formulas and labels at runtime, compiles the supported grammar and calculates business measures from Base. It does not substitute Belgium's rules.

Automatic compilation requires the original KPI sheets. Unknown formulas, external business dependencies or unsupported layouts fail clearly. An unprovided-country file containing only Base needs a previously audited profile; its KPI definitions cannot be inferred from its country name. Named supplied-country profiles check actual formulas/fixed structure when KPI sheets are present, rejecting unexpected template drift.

The shipped rules preserve all known source inconsistencies. A future corrected business rule requires an explicit profile audit; changing formulas silently would invalidate comparisons with these sources.

## 9. Evidence and limits

The standard profiles were independently compared with their supplied source cells, with known numeric manual inputs explicitly provided. Every available result matched; missing historical values, dash placeholders and source division errors were accounted for separately. All five standard profiles also produced identical cells, statistics, issues and completeness from actual Base-only copies. The Nordic Base-only check covers all twelve KPI sheets and required external inputs.

Italy's 197 formulas also matched an independent evaluator. Direct extraction verification establishes faithful copying of stored results; it is not a native Excel recalculation or proof that saved caches are fresh. Deleted records cannot be reconstructed, and no audit here establishes full business-population completeness. See `VALIDATION.md` and the machine-readable validation files for final execution evidence and test scope.

### Source SHA-256 identities

The classifications and frozen rules are tied to these exact supplied files:

- `AUSTRIA(1).xlsx`: `a0ed5a6f53c5a306bcef61b2822c81b36884320017fbdd6063bce8001e5db379`

- `BELGIUM(2).xlsx`: `3d911daeaafbce66f924e404ad21ac90d56d087d0bec76bb919f27c1fca7f276`

- `FRANCE.xlsx`: `39a6cc21f45cb87e9bf3c63f07334020a9c4efefb3d2e0db1314d52d52b48d78`

- `GERMANY.xlsx`: `486be1db299256318a60dcd742eeabb2c12b402a13b93446e48815a20ed37c4b`

- `ITALY.xlsx`: `8d18cda188b08c83066dbb1d39bda82bdfa22634feef75c9cdd40ad905c66143`

- `NORDICS(1).xlsx`: `a1421e96e92ca2638e88c5beb74d6d01d084c796743287276f785c1e92d29636`

- `RCS(2).xlsx`: `fec1369efb1dca9d0b5c493fba2f142a805635077ff0c601f598c6bbce882d8a`

- `ROMANIA(1).xlsx`: `d0ee09023f00179826c954011872b74f9149a2a7ec4f72bdc141742721dbbd66`

- `SPAIN.xlsx`: `6ddce960489315900cb51c12f50322532d5529288da7aaba0b77f13017d5ad98`
