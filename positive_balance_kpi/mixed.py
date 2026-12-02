"""Process a quarter's base/non_base folders into a common JSON report."""
from __future__ import annotations

import argparse
from concurrent.futures import ProcessPoolExecutor, as_completed
from copy import deepcopy
from datetime import datetime
from decimal import Decimal
import json
from pathlib import Path
import re
import sys

from .cli import read_json_object, write_json_atomic, ConfigurationError
from .profiles import calculate_profile, compile_profile, load_profile, normalize_formula, matching_profiles
from .reader import parse_number
from .unified import normalize_report
from .workbook import read_workbook


EXTENSIONS = {'.xlsx', '.xlsm'}
KPI_NAME = re.compile(r'(?:.*_)?KPI_\d+$', re.I)
PARAMETERS = ('reporting_date', 'stock_year', 'country', 'currency', 'amount_unit')
OPTIONS = set(PARAMETERS) | {'profile', 'manual_inputs', 'fx_rates', 'header_row', 'column_map',
                            'workbook_parameters', 'workbook_manual_inputs'}


def _native(value):
    if isinstance(value, Decimal):
        return int(value) if value == value.to_integral_value() else float(value)
    if isinstance(value, dict):
        return {key: _native(item) for key, item in value.items()}
    if isinstance(value, (list, tuple)):
        return [_native(item) for item in value]
    return value.isoformat() if isinstance(value, datetime) else value


def _merge(*layers):
    output = {}
    for layer in layers:
        if not isinstance(layer, dict):
            raise ConfigurationError('Each defaults/files configuration entry must be an object')
        unknown = set(layer) - OPTIONS
        if unknown:
            raise ConfigurationError('Unknown configuration keys: ' + ', '.join(sorted(unknown)))
        for key, value in layer.items():
            if key in {'manual_inputs', 'fx_rates', 'column_map'}:
                if not isinstance(value, dict):
                    raise ConfigurationError(f'{key} must be an object')
                output[key] = {**output.get(key, {}), **value}
            else:
                output[key] = value
    for option in ('workbook_parameters', 'workbook_manual_inputs'):
        if option in output and not isinstance(output[option], bool):
            raise ConfigurationError(f'{option} must be true or false')
    if output.get('profile') is not None and not isinstance(output['profile'], str):
        raise ConfigurationError('profile must be an audited name, auto, or a path to a frozen .json profile')
    return output


def _cell(snapshot, sheet, address):
    return snapshot.get('sheets', {}).get(sheet, {}).get('cells', {}).get(address, {})


def _value(snapshot, sheet, address):
    return _cell(snapshot, sheet, address).get('value')


def _metadata(snapshot, options, mode):
    observed = {
        'country': _value(snapshot, 'KPI_1', 'B4'),
        'currency': _value(snapshot, 'KPI_1', 'B5'),
        'reporting_date': _value(snapshot, 'KPI_1', 'G4'),
        'stock_year': _value(snapshot, 'KPI_1', 'A13' if options.get('profile') == 'nordics' else 'A12'),
    }
    addresses = {'country': 'KPI_1!B4', 'currency': 'KPI_1!B5', 'reporting_date': 'KPI_1!G4',
                 'stock_year': 'KPI_1!' + ('A13' if options.get('profile') == 'nordics' else 'A12')}
    if 'Quantitative follow up' in snapshot.get('sheets', {}):
        observed.update(country=_value(snapshot, 'Quantitative follow up', 'A1'),
                        reporting_date=_value(snapshot, 'Quantitative follow up', 'B1'))
        addresses.update(country='Quantitative follow up!A1', reporting_date='Quantitative follow up!B1')
        # EUR is explicitly in this alternative template's amount column header.
        if '€' in str(_value(snapshot, 'Quantitative follow up', 'D4')):
            observed['currency'] = 'EUR'
            addresses['currency'] = 'Quantitative follow up!D4'
    result, sources = {}, {}
    for key in PARAMETERS:
        if options.get(key) is not None:
            result[key] = options[key]
            sources[key] = 'configuration'
        elif options.get('workbook_parameters') and observed.get(key) is not None:
            result[key] = observed[key]
            sources[key] = addresses[key]
    if result.get('reporting_date') is not None:
        text = str(result['reporting_date'])
        try:
            parsed = datetime.fromisoformat(text)
            if parsed.tzinfo is not None or any((parsed.hour, parsed.minute, parsed.second, parsed.microsecond)):
                raise ValueError('Reporting dates must be timezone-free midnight values')
            result['reporting_date'] = parsed.date().isoformat()
        except ValueError as exc:
            raise ConfigurationError('reporting_date must be YYYY-MM-DD or an Excel date in the reporting-date cell') from exc
    if result.get('stock_year') is not None:
        value = result['stock_year']
        if isinstance(value, bool) or not isinstance(value, (int, float, Decimal)) or int(value) != value:
            raise ConfigurationError('stock_year must be an integer')
        result['stock_year'] = int(value)
    required = PARAMETERS if mode in {'base', 'hybrid', 'base_only'} else ('reporting_date', 'country', 'currency', 'amount_unit')
    missing = [key for key in required if result.get(key) is None]
    if missing:
        raise ConfigurationError('Missing explicit reporting parameters: ' + ', '.join(missing) +
                                 '. Supply config.json; workbook_parameters=true can read existing report metadata.')
    if result.get('amount_unit') not in {'units', 'thousands'}:
        raise ConfigurationError('amount_unit must be units or thousands; no automatic scaling is inferred')
    if not re.fullmatch(r'[A-Z]{3}', str(result.get('currency', ''))):
        raise ConfigurationError('currency must be an uppercase three-letter code')
    # Never label a saved Q2 result or a Q2 historical/manual input as Q3.
    for key in ('reporting_date', 'currency', 'stock_year'):
        original = observed.get(key)
        if original is not None and key in result:
            a, b = str(original), str(result[key])
            if key == 'reporting_date':
                try:
                    source_date = datetime.fromisoformat(a)
                except ValueError as exc:
                    raise ConfigurationError('Source reporting-date cell is not a valid Excel/ISO date') from exc
                if source_date.tzinfo is not None or any((source_date.hour, source_date.minute, source_date.second, source_date.microsecond)):
                    raise ConfigurationError('Source reporting date contains a time or timezone; no midnight boundary is assumed')
                a, b = source_date.date().isoformat(), b[:10]
            elif key == 'stock_year' and isinstance(original, (int, float, Decimal)):
                a = str(int(original))
            if a != b:
                raise ConfigurationError(f'{key} conflict: configuration has {b!r}, source {addresses[key]} has {a!r}. '
                                         'Use matching report metadata; Base-only recalculation can use separate explicit parameters.')
    return _native(result), sources


def _check_profile(spec, snapshot, *, nordics=False):
    """Reject template drift; missing sheets are allowed for a Base-only input."""
    differences = []
    for name, actual_sheet in snapshot.get('sheets', {}).items():
        if name not in spec.get('sheets', {}):
            if KPI_NAME.fullmatch(name):
                differences.append({'cell': name, 'reason': 'extra_KPI_sheet_not_in_profile'})
            continue
        expected = spec['sheets'][name]['cells']
        actual = actual_sheet['cells']
        for address in set(expected) | set(actual):
            old, new = expected.get(address), actual.get(address)
            if old is None:
                # Extra notes are retained by overlaying the live presentation.
                if new and new.get('source_formula'):
                    differences.append({'cell': f'{name}!{address}', 'reason': 'extra_formula'})
                continue
            if new is not None and old.get('number_format') != new.get('number_format'):
                differences.append({'cell': f'{name}!{address}', 'reason': 'number_format_changed'})
            old_formula = old.get('source_formula')
            new_formula = (new or {}).get('source_formula')
            if old_formula or new_formula:
                if old_formula is None or new_formula is None or normalize_formula(old_formula) != normalize_formula(new_formula):
                    differences.append({'cell': f'{name}!{address}', 'reason': 'formula_changed'})
                continue
            rule = old.get('rule', {})
            explicit = rule.get('op') in {'manual', 'parameter'} or old.get('input') in {'manual', 'reporting_date', 'country', 'fx_rate'}
            if nordics:
                # Input-tagging is supplied by the audited Nordics rule file.
                explicit = explicit or bool(old.get('fx_currency')) or old.get('input_kind') in {'manual','reporting_date','country','fx_rate'}
            if explicit or old.get('placeholder'):
                continue
            if new is not None and old.get('source_literal') != new.get('value'):
                differences.append({'cell': f'{name}!{address}', 'reason': 'fixed_literal_or_label_changed'})
    if differences:
        detail = ', '.join(d['cell'] + ' (' + d['reason'] + ')' for d in differences[:12])
        raise ConfigurationError('Workbook differs from the selected audited calculation profile: ' + detail +
                                 '. Use profile=auto for a supported standard layout, or audit the changed template.')


def _manual_values(spec, snapshot, options, direct_sheets):
    values, origins = {}, {}
    keys = spec.get('manual_cells', [])
    if options.get('workbook_manual_inputs'):
        for key in keys:
            sheet, address = key.rsplit('!', 1)
            if sheet in direct_sheets:
                continue
            cell = _cell(snapshot, sheet, address)
            # Only actual literal manual inputs are used. A formula cache is not
            # a manual input and is never substituted for an unavailable value.
            if not cell or cell.get('source_formula') or cell.get('status') in {'error','unavailable'}:
                continue
            value = cell.get('value')
            try:
                value = parse_number(value)
            except (TypeError, ValueError):
                continue
            if value is not None:
                values[key] = _native(value)
                origins[key] = key + ' (reported literal input)'
    for key, value in options.get('manual_inputs', {}).items():
        if key not in keys:
            raise ConfigurationError('Unknown manual-input cell for this profile: ' + key)
        if value is not None and (isinstance(value, bool) or not isinstance(value, (int, float, Decimal))):
            raise ConfigurationError('Manual inputs must be numeric or null: ' + key)
        values[key], origins[key] = _native(value), 'configuration'
    return values, origins


def _fx_values(spec, snapshot, options, reporting_date):
    values, origins = {}, {}
    if options.get('workbook_parameters'):
        for sheet_name, sheet in spec.get('sheets', {}).items():
            for address, item in sheet.get('cells', {}).items():
                if item.get('input') != 'fx_rate' or str(item.get('lookup_date', ''))[:10] != reporting_date[:10]:
                    continue
                cell = _cell(snapshot, sheet_name, address)
                if not cell or cell.get('source_formula') or cell.get('status') in {'error','unavailable'}:
                    continue
                rate = parse_number(cell.get('value'))
                if rate is not None:
                    values[item['currency']] = _native(rate)
                    origins[item['currency']] = f'{sheet_name}!{address} (EUR per local unit at {reporting_date})'
    for currency, rate in options.get('fx_rates', {}).items():
        if currency not in {'SEK','DKK','NOK'}:
            raise ConfigurationError('Nordics FX currencies must be SEK, DKK or NOK: ' + currency)
        if isinstance(rate, bool) or not isinstance(rate, (int,float,Decimal)) or not Decimal(str(rate)).is_finite() or rate <= 0:
            raise ConfigurationError(f'FX rate for {currency} must be a positive finite number')
        if currency in values and Decimal(str(values[currency])) != Decimal(str(rate)):
            raise ConfigurationError(f'FX rate conflict for {currency}: configuration differs from the reported rate for {reporting_date}')
        values[currency], origins[currency] = _native(rate), 'configuration'
    return values, origins


def _is_direct_issue(issue, direct_sheets):
    if issue.get('code') in {'FORMULA_CACHE_FRESHNESS_UNKNOWN', 'SOURCE_EXCEL_ERRORS', 'MISSING_FORMULA_CACHES'}:
        return bool(direct_sheets)
    return True


def _overlay_presentation(calculated, snapshot, direct_sheets):
    sheets = deepcopy(calculated)
    for name, actual in snapshot.get('sheets', {}).items():
        if name in direct_sheets or name not in sheets:
            sheets[name] = deepcopy(actual)
            continue
        # Retain every original extra note, comment and hidden/merged detail,
        # while computed cells remain the authoritative values for Base sheets.
        for key in ('merged_ranges','hidden_rows','hidden_columns','state','bounds'):
            if key in actual:
                sheets[name][key] = deepcopy(actual[key])
        for address, cell in actual['cells'].items():
            if address not in sheets[name]['cells']:
                if cell.get('source_formula'):
                    raise ConfigurationError(f'Uncalculated extra formula {name}!{address}')
                sheets[name]['cells'][address] = deepcopy(cell)
            elif cell.get('comment'):
                sheets[name]['cells'][address]['comment'] = deepcopy(cell['comment'])
    return sheets


def process_file(path, *, folder, options, relative_input=None):
    """Calculate Base-driven KPI sheets and extract independent sheets exactly."""
    path = Path(path)
    snapshot = read_workbook(path)
    classification = snapshot['classification']
    detected = classification['mode']
    has_kpis = bool(classification['per_sheet'])
    if folder == 'base':
        if not classification['base_present']:
            raise ConfigurationError('The base folder requires a Base worksheet')
        if has_kpis and detected == 'non_base':
            raise ConfigurationError('These KPI sheets do not depend on Base; put this workbook in non_base')
        if classification['unresolved']:
            raise ConfigurationError('Base dependencies cannot be verified: ' + str(classification['unresolved'][:3]))
        mode = detected if has_kpis else 'base_only'
    elif folder == 'non_base':
        if detected in {'base','hybrid'}:
            raise ConfigurationError('Some KPI sheets depend on Base; put this workbook in base for calculation/hybrid processing')
        if classification['base_present'] and not snapshot['sheets']:
            raise ConfigurationError('A Base-only workbook has no reported KPI sheets to extract; put it in base and select an audited profile')
        mode = detected
    else:
        raise ConfigurationError('Each workbook must be in base or non_base')
    options = dict(options)
    profile_selection = 'explicit_configuration' if options.get('profile') not in {None,'auto'} else None
    if folder == 'base' and options.get('profile') in {None,'auto'}:
        if all(prefix+'KPI_1' in snapshot['sheets'] for prefix in ('DEN_','SWE_','NOR_')):
            options['profile'], profile_selection = 'nordics', 'audited_Nordics_layout_checked_against_profile'
        else:
            options['profile'] = 'auto'
            formulas = {f'{name}!{address}':cell['source_formula']
                        for name,sheet in snapshot['sheets'].items()
                        for address,cell in sheet['cells'].items() if cell.get('source_formula')}
            for candidate in matching_profiles(formulas):
                try:
                    _check_profile(load_profile(candidate),snapshot)
                except ConfigurationError:
                    continue
                options['profile'],profile_selection = candidate,'audited_formula_and_layout_match'
                break
            profile_selection = profile_selection or 'compile_actual_supported_formula_text'
    parameters, parameter_sources = _metadata(snapshot, options, mode)
    source = {'file': path.name, 'relative_path': relative_input or path.name,
              'sha256': snapshot['sha256'], 'folder': folder, 'mode': mode,
              'classification': classification, 'parameter_sources': parameter_sources,
              'sheet_methods': {}, 'cached_formula_freshness': 'not_applicable'}
    calculation_helpers = {}
    if folder == 'non_base':
        sheets, issues = snapshot['sheets'], snapshot['issues']
        source.update(data_sheets_read=list(sheets), base_records_read=False,
                      cached_formula_freshness='unknown; saved values extracted without recalculation',
                      sheet_methods={name:'reported_cells' for name in sheets})
    else:
        profile = options['profile']
        if profile == 'nordics':
            from .nordics import calculate_nordics, load_nordics_rules
            spec = load_nordics_rules()
        else:
            if profile == 'auto' and not has_kpis:
                raise ConfigurationError('A Base-only file requires an explicit audited profile in config.json; auto needs the original KPI formulas')
            if profile.lower().endswith('.json'):
                spec = _native(read_json_object(Path(profile)))
                if not isinstance(spec.get('sheets'),dict) or not isinstance(spec.get('manual_cells'),list):
                    raise ConfigurationError('The selected file is not a compiled Base calculation profile')
            else:
                spec = compile_profile(path) if profile == 'auto' else load_profile(profile)
        if profile != 'auto':
            _check_profile(spec, snapshot, nordics=profile == 'nordics')
        direct_sheets = {name for name, info in classification['per_sheet'].items() if not info['depends_on_base']}
        manual, manual_origins = _manual_values(spec, snapshot, options, direct_sheets)
        fx_rates, fx_sources = ({}, {})
        if profile == 'nordics':
            fx_rates, fx_sources = _fx_values(spec, snapshot, options, parameters['reporting_date'])
            nordic_parameters = {**parameters, **{key: options[key]
                                  for key in ('header_row', 'column_map') if key in options}}
            calculated = calculate_nordics(path, nordic_parameters, manual_inputs=manual, fx_rates=fx_rates)
            calculation_helpers = calculated.get('derived_helpers', {})
        else:
            calculated = calculate_profile(path, parameters, profile=spec, manual_inputs=manual,
                                           header_row=options.get('header_row'), column_map=options.get('column_map'))
            calculation_helpers = {name: sheet['cells'] for name,sheet in calculated['sheets'].items() if not KPI_NAME.fullmatch(name)}
        sheets = _overlay_presentation(calculated['sheets'], snapshot, direct_sheets)
        issues = [i for i in snapshot['issues'] if _is_direct_issue(i, direct_sheets)]
        for issue in calculated.get('issues', []):
            cells = issue.get('cells', '')
            if issue.get('code') == 'MISSING_MANUAL_INPUT' and isinstance(cells, str) and cells.rsplit('!',1)[0] in direct_sheets:
                continue
            issues.append(issue)
        if direct_sheets:
            issues.append({'code':'HYBRID_SOURCE', 'severity':'info', 'sheets':sorted(direct_sheets),
                           'message':'These KPI sheets are independently reported. Their cells are extracted directly while the other KPI sheets are calculated from Base.'})
        source.update(profile=profile, profile_selection=profile_selection,
                      profile_validation=calculated.get('validation_status','audited_reference'),
                      input_matches_audited_reference_bytes=snapshot['sha256']==spec.get('reference_sha256'),
                      base_records_read=True, base_statistics=calculated.get('source',{}).get('statistics',{}),
                      base_reader=calculated.get('source',{}).get('reader'),
                      data_sheets_read=['Base',*sorted(direct_sheets)],
                      configuration_sheets_read=sorted(snapshot['sheets']),
                      manual_input_sources=manual_origins, manual_inputs_used=manual,
                      fx_rates=fx_rates, fx_rate_sources=fx_sources,
                      cached_formula_freshness='unknown for directly extracted sheets' if direct_sheets else 'not_used_for_Base_calculations',
                      sheet_methods={name:'reported_cells' if name in direct_sheets else 'Base_calculation'
                                     for name in sheets if KPI_NAME.fullmatch(name)})
        # Preserve evidence of old saved values separately; they do not supply
        # any Base calculation or overwrite newly computed values.
        source['original_cached_error_count'] = sum(c.get('status') == 'error' for s in snapshot['sheets'].values() for c in s['cells'].values())
    for sheet_name, sheet in sheets.items():
        method = source['sheet_methods'].get(sheet_name)
        for cell in sheet.get('cells', {}).values():
            if method == 'reported_cells' or cell.get('status') == 'reported':
                cell['source_method'] = 'reported_formula_cache' if cell.get('source_formula') else 'reported_literal'
            elif cell.get('status') == 'manual_input':
                cell['source_method'] = 'explicit_manual_input'
            elif cell.get('status') == 'parameter':
                cell['source_method'] = 'explicit_parameter'
            elif cell.get('source_formula'):
                cell['source_method'] = 'Base_calculation'
            else:
                cell['source_method'] = 'profile_literal_or_input'
    report = normalize_report(sheets, parameters, source, issues)
    report['calculation_helpers'] = _native(calculation_helpers)
    report['source']['defined_names'] = snapshot['defined_names']
    report['source']['workbook_calculation_settings'] = snapshot['calculation_settings']
    return _native(report)


def _job(job):
    path, relative, folder, options = job
    try:
        report = process_file(path, folder=folder, options=options, relative_input=relative)
        return {'relative_input':relative, 'status':report['quality']['status'], 'report':report}
    except Exception as exc:
        return {'relative_input':relative, 'status':'error', 'error':{'type':type(exc).__name__,'message':str(exc)}}


def _inputs(root):
    found = []
    for folder in ('base','non_base'):
        directory = root / folder
        if not directory.is_dir():
            raise ConfigurationError(f'Missing input subfolder: {directory}. Expected base and non_base.')
        for path in sorted(directory.rglob('*')):
            if path.is_file() and path.suffix.lower() in EXTENSIONS and not path.name.startswith('~$'):
                found.append((path, path.relative_to(root).as_posix(), folder))
    unexpected = [p.name for p in root.iterdir() if p.is_file() and p.suffix.lower() in EXTENSIONS and not p.name.startswith('~$')]
    if unexpected:
        raise ConfigurationError('Workbooks must be placed inside base/non_base, not at the input root: ' + ', '.join(unexpected))
    if not found:
        raise ConfigurationError('No .xlsx/.xlsm workbooks found inside base or non_base')
    return found


def run_folder(input_directory, *, output_directory=None, config_path=None, jobs=1, overwrite=False,
               require_complete=False, individual_files=False):
    root = Path(input_directory).resolve()
    if not root.is_dir():
        raise ConfigurationError(f'Input folder does not exist: {root}')
    if jobs < 1:
        raise ConfigurationError('jobs must be at least 1')
    explicit_config = config_path is not None
    config_path = Path(config_path).resolve() if explicit_config else root/'config.json'
    if explicit_config and not config_path.is_file():
        raise FileNotFoundError(f'Configuration file does not exist: {config_path}')
    config = read_json_object(config_path) if config_path.is_file() else {}
    if set(config) - {'schema_version','defaults','files','expected_files','notes','sources'}:
        raise ConfigurationError('Unknown top-level configuration keys')
    defaults = _merge(config.get('defaults',{}))
    overrides = config.get('files',{})
    if not isinstance(overrides,dict):
        raise ConfigurationError('files must map relative paths to configuration objects')
    for key, value in overrides.items():
        if not isinstance(key,str) or '\\' in key or Path(key).is_absolute() or '..' in Path(key).parts:
            raise ConfigurationError('Configuration file keys must be relative paths with / separators')
        _merge(value)
    inputs = _inputs(root)
    selected = {relative for _, relative, _ in inputs}
    expected = config.get('expected_files', [])
    if not isinstance(expected, list) or not all(isinstance(item, str) for item in expected):
        raise ConfigurationError('expected_files must be a list of relative input paths')
    unused = set(overrides) - selected - set(expected)
    if unused:
        raise ConfigurationError('Per-file configuration keys do not match selected inputs: ' + ', '.join(sorted(unused)))
    output = Path(output_directory).resolve() if output_directory else Path('output').resolve()/root.name
    try:
        output.relative_to(root)
    except ValueError:
        pass
    else:
        raise ConfigurationError('Use an output directory outside the input directory')
    destinations = [output/'reports.json', output/'manifest.json']
    if individual_files:
        individual_destinations = [output/'files'/Path(relative).with_suffix('.json') for _, relative, _ in inputs]
        normalized_destinations = [str(p).casefold() for p in individual_destinations]
        if len(set(normalized_destinations)) != len(normalized_destinations):
            raise ConfigurationError('Multiple inputs map to the same individual JSON output filename')
        destinations.extend(individual_destinations)
    protected = {p.resolve() for p, _, _ in inputs} | {config_path.resolve()}
    if any(p.resolve() in protected for p in destinations):
        raise ConfigurationError('Output would overwrite an input or configuration file')
    if not overwrite and any(p.exists() for p in destinations):
        raise FileExistsError('Output already exists; choose a different --output-dir or pass --overwrite')
    tasks = []
    for path, relative, folder in inputs:
        settings = _merge(defaults,overrides.get(relative,{}))
        if isinstance(settings.get('profile'),str) and settings['profile'].lower().endswith('.json'):
            profile_path = Path(settings['profile'])
            settings['profile'] = str((config_path.parent/profile_path).resolve() if not profile_path.is_absolute() else profile_path)
        tasks.append((str(path),relative,folder,settings))
    profile_inputs = {Path(settings['profile']).resolve() for _, _, _, settings in tasks
                      if isinstance(settings.get('profile'), str) and settings['profile'].lower().endswith('.json')}
    if any(p.resolve() in profile_inputs for p in destinations):
        raise ConfigurationError('Output would overwrite a frozen calculation profile')
    results = []
    if jobs == 1:
        for task in tasks:
            result = _job(task)
            results.append(result)
            print(f"{result['relative_input']}: {result['status']}" +
                  (f" — {result['error']['message']}" if 'error' in result else ''), file=sys.stderr)
    else:
        with ProcessPoolExecutor(max_workers=jobs) as pool:
            futures = {pool.submit(_job,task):task for task in tasks}
            for future in as_completed(futures):
                try:
                    result = future.result()
                except Exception as exc:
                    result = {'relative_input':futures[future][1],'status':'error','error':{'type':type(exc).__name__,'message':str(exc)}}
                results.append(result)
                print(f"{result['relative_input']}: {result['status']}",file=sys.stderr)
    results.sort(key=lambda r:r['relative_input'])
    reports = [r['report'] for r in results if 'report' in r]
    errors = [{k:v for k,v in r.items() if k != 'report'} for r in results if r['status']=='error']
    summary = {'files':len(results),'processed':len(reports),'complete':sum(r['status']=='complete' for r in results),
               'partial':sum(r['status']=='partial' for r in results),'errors':len(errors),
               'additional_reports':sum(len(r['additional_reports']) for r in reports)}
    code = 2 if errors else 3 if require_complete and summary['partial'] else 0
    missing_expected = [f for f in expected if f not in selected]
    output_payload = {'schema_version':'3.0','input_folder':root.name,'summary':summary,
                      'expected_but_not_supplied':missing_expected,'reports':reports,'errors':errors,
                      'aggregation_policy':'Reports and nested country/historical reports are not added together. Their populations, currencies and periods may overlap or differ.'}
    manifest = {'schema_version':'3.0','input_folder':str(root),'output_folder':str(output),'exit_code':code,
                'summary':summary,'expected_but_not_supplied':missing_expected,
                'files':[{k:v for k,v in r.items() if k!='report'} | (
                    {'entity':r['report']['entity'],'mode':r['report']['source']['mode'],
                     'currency':r['report']['currency'],'reporting_date':r['report']['reporting_date'],
                     'unavailable_cells':r['report']['quality']['unavailable_cells'],
                     'not_reported_sections':r['report']['quality']['not_reported_sections'],
                     'issue_codes':sorted({i['code'] for i in r['report']['quality']['issues']})}
                    if 'report' in r else {}) for r in results]}
    if individual_files:
        for result in results:
            if 'report' not in result:
                continue
            destination=output/'files'/Path(result['relative_input']).with_suffix('.json')
            write_json_atomic(destination,result['report'],overwrite=overwrite)
    write_json_atomic(output/'reports.json',output_payload,overwrite=overwrite)
    write_json_atomic(output/'manifest.json',manifest,overwrite=overwrite)
    return {'output':str(output/'reports.json'),'manifest':str(output/'manifest.json'),
            'summary':summary,'exit_code':code}


def main(argv=None):
    parser=argparse.ArgumentParser(description='Process base and non_base subfolders into one uniform KPI JSON.')
    parser.add_argument('input_folder',type=Path,help='For example input/Q2_2026; must contain base and non_base')
    parser.add_argument('--output-dir',type=Path,help='Default: output/<input-folder-name>')
    parser.add_argument('--config',type=Path,help='Default: <input-folder>/config.json')
    parser.add_argument('--jobs',type=int,default=1,help='Independent workbook workers; more workers use more memory')
    parser.add_argument('--overwrite',action='store_true')
    parser.add_argument('--require-complete',action='store_true',help='Save JSON but exit3 for unavailable results or absent standard sections')
    parser.add_argument('--individual-files',action='store_true',help='Also save one JSON per source workbook')
    args=parser.parse_args(argv)
    try:
        result=run_folder(args.input_folder,output_directory=args.output_dir,config_path=args.config,jobs=args.jobs,
                          overwrite=args.overwrite,require_complete=args.require_complete,individual_files=args.individual_files)
        print(json.dumps(result,ensure_ascii=False))
        return result['exit_code']
    except Exception as exc:
        print(f'ERROR: {type(exc).__name__}: {exc}',file=sys.stderr)
        return 2


if __name__=='__main__':
    raise SystemExit(main())
