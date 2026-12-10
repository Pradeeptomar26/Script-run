"""Bulk channel export: every Metabase database, grouped by UTM source.

    python bulk_export.py                        # yesterday
    python bulk_export.py 2026-11-01 2026-12-01  # start and end, end exclusive
    python bulk_export.py 2026-12-03             # one day

Writes reports/<start>_<end>_<timestamp>/ with Combined_Report.csv,
WhatsApp_Report.csv, SMS_Report.csv and Combined_Channel_Report.xlsx.

Needs a .env beside this file:

    METABASE_URL=http://13.204.226.144:3000
    METABASE_EMAIL=you@fintechcloud.com
    METABASE_PASSWORD=your password
"""
import os
import re
import sys
import json
import requests
import pandas as pd
from pathlib import Path
from datetime import date, datetime, timedelta
from dotenv import load_dotenv
from concurrent.futures import ThreadPoolExecutor, as_completed

# CONFIGURATION
BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / '.env')
BASE_URL = os.getenv('METABASE_URL', '').rstrip('/')
EMAIL = os.getenv('METABASE_EMAIL')
PASSWORD = os.getenv('METABASE_PASSWORD')

# Dates come from the command line so the file never needs editing.
# No arguments means yesterday; END is always exclusive.
_args = [a for a in sys.argv[1:] if not a.startswith('-')]
_yesterday = date.today() - timedelta(days=1)
START_DATE = _args[0] if _args else _yesterday.isoformat()
END_DATE = _args[1] if len(_args) > 1 else (
    date.fromisoformat(START_DATE) + timedelta(days=1)).isoformat()

MAX_WORKERS = 5
TEST_MODE = False
TEST_DATABASE_ID = 172
EXCLUDED_IDS = {190, 191, 212}
# Optional: approved production database IDs. Empty = all eligible PostgreSQL DBs.
INCLUDED_IDS = set()

start = date.fromisoformat(START_DATE)
end = date.fromisoformat(END_DATE)
if start >= end:
    raise ValueError('Invalid date range')

INHOUSE_SQL = f'''
WITH lead_summary AS (
    SELECT LD.source, LD.created_at::date AS report_date,
           COUNT(DISTINCT LD.id) AS total_leads,
           COUNT(DISTINCT CASE WHEN LD.lead_stage = 'HARD_REJECT'
                               THEN LD.id END) AS hard_reject
    FROM public."Lead" AS LD
    WHERE LD.created_at >= TIMESTAMP '{start} 00:00:00'
      AND LD.created_at < TIMESTAMP '{end} 00:00:00'
      AND LD.is_reloan_case = FALSE
    GROUP BY LD.source, LD.created_at::date
), disbursal_summary AS (
    SELECT LD.source, D.disbursal_date::date AS report_date,
           COUNT(DISTINCT D.id) AS total_disbursed,
           SUM(D.loan_amount) AS total_disbursed_loan_amount
    FROM public."Disbursal" AS D
    INNER JOIN public."Lead" AS LD ON D.lead_id = LD.id
    WHERE D.disbursal_date >= TIMESTAMP '{start} 00:00:00'
      AND D.disbursal_date < TIMESTAMP '{end} 00:00:00'
      AND D.is_disbursed = TRUE
      AND LD.is_reloan_case = FALSE
    GROUP BY LD.source, D.disbursal_date::date
)
SELECT current_database() AS database_name,
       COALESCE(L.source, D.source) AS source,
       COALESCE(L.report_date, D.report_date) AS report_date,
       COALESCE(L.total_leads, 0) AS total_leads,
       COALESCE(L.hard_reject, 0) AS hard_reject,
       COALESCE(D.total_disbursed, 0) AS total_disbursed,
       COALESCE(D.total_disbursed_loan_amount, 0) AS total_disbursed_loan_amount
FROM lead_summary AS L
FULL OUTER JOIN disbursal_summary AS D
  ON L.source = D.source AND L.report_date = D.report_date
ORDER BY report_date, source;
'''

EIGHTBYTE_SQL = f'''
WITH user_summary AS (
    SELECT COALESCE(LOWER(TRIM(UT."utmSource")), 'unknown') AS source,
           U."createdAt"::date AS report_date,
           COUNT(DISTINCT U.id) AS total_leads,
           COUNT(DISTINCT CASE WHEN EXISTS (
               SELECT 1 FROM public.loans AS HR
               WHERE HR."userId" = U.id
                 AND HR.status::text = 'HARD_REJECTED'
           ) THEN U.id END) AS hard_reject
    FROM public.users AS U
    LEFT JOIN LATERAL (
        SELECT NULLIF(LOWER(TRIM(UT1."utmSource")), '') AS "utmSource"
        FROM public.utm_tracking AS UT1
        WHERE UT1."userId" = U.id
        ORDER BY UT1."capturedAt" DESC NULLS LAST
        LIMIT 1
    ) AS UT ON TRUE
    WHERE U."createdAt" >= TIMESTAMP '{start} 00:00:00'
      AND U."createdAt" < TIMESTAMP '{end} 00:00:00'
    GROUP BY COALESCE(LOWER(TRIM(UT."utmSource")), 'unknown'), U."createdAt"::date
), disbursal_summary AS (
    SELECT LOWER(TRIM(UT."utmSource")) AS source,
           LN."disbursementDate"::date AS report_date,
           COUNT(DISTINCT LN.id) AS total_disbursed,
           SUM(LN.amount) AS total_disbursed_loan_amount
    FROM public.loans AS LN
    INNER JOIN public.disbursements AS D ON D."loanId" = LN.id
    INNER JOIN public.users AS U ON U.id = LN."userId"
    INNER JOIN LATERAL (
        SELECT NULLIF(LOWER(TRIM(UT1."utmSource")), '') AS "utmSource"
        FROM public.utm_tracking AS UT1
        WHERE UT1."userId" = U.id
          AND NULLIF(TRIM(UT1."utmSource"), '') IS NOT NULL
        ORDER BY UT1."capturedAt" DESC NULLS LAST
        LIMIT 1
    ) AS UT ON TRUE
    WHERE LN."disbursementDate" >= TIMESTAMP '{start} 00:00:00'
      AND LN."disbursementDate" < TIMESTAMP '{end} 00:00:00'
      AND LN."is_repeat_loan" = FALSE
    GROUP BY LOWER(TRIM(UT."utmSource")), LN."disbursementDate"::date
)
SELECT current_database() AS database_name,
       COALESCE(L.source, D.source) AS source,
       COALESCE(L.report_date, D.report_date) AS report_date,
       COALESCE(L.total_leads, 0) AS total_leads,
       COALESCE(L.hard_reject, 0) AS hard_reject,
       COALESCE(D.total_disbursed, 0) AS total_disbursed,
       COALESCE(D.total_disbursed_loan_amount, 0) AS total_disbursed_loan_amount
FROM user_summary AS L
FULL OUTER JOIN disbursal_summary AS D
  ON L.source = D.source AND L.report_date = D.report_date
ORDER BY report_date, source;
'''

OUTPUT_DIR = BASE_DIR / 'reports' / f'{start}_{end}_{datetime.now():%Y%m%d_%H%M%S}'
BRAND_DIR = OUTPUT_DIR / 'Brand_Wise'
ERROR_DIR = OUTPUT_DIR / 'Error_Logs'
LOG_COLUMNS = ['Database_ID', 'Database_Name', 'Schema', 'Status', 'Rows', 'Error']


def execute_sql(headers, db_id, sql, stage):
    payload = {'database': db_id, 'type': 'native',
               'native': {'query': sql, 'template_tags': {}}, 'parameters': []}
    response = requests.post(f'{BASE_URL}/api/dataset', headers=headers,
                             json=payload, timeout=(15, 300), allow_redirects=False)
    try:
        result = response.json()
    except ValueError:
        raise RuntimeError(f'{stage}: non-JSON response; HTTP {response.status_code}')
    if not isinstance(result, dict):
        raise RuntimeError(f'{stage}: unexpected response format')
    if not response.ok or result.get('status') == 'failed' or result.get('error'):
        details = {k: result.get(k) for k in ('status', 'error', 'error_type', 'cause', 'via', 'message', 'error_details')}
        details['http_status'] = response.status_code
        # Diagnostic files may contain internal SQL/schema information; keep private.
        (ERROR_DIR / f'{db_id}_{stage}.json').write_text(json.dumps(details, indent=2, default=str), encoding='utf-8')
        raise RuntimeError(f'{stage}: HTTP {response.status_code}: ' + str(details.get('cause') or details.get('error') or details.get('message') or 'Unknown error'))
    data = result.get('data')
    if result.get('status') not in (None, 'completed') or not isinstance(data, dict) or 'rows' not in data or 'cols' not in data:
        details = {'http_status': response.status_code, 'status': result.get('status'), 'keys': list(result), 'data_keys': list(data) if isinstance(data, dict) else [], 'message': result.get('message')}
        (ERROR_DIR / f'{db_id}_{stage}.json').write_text(json.dumps(details, indent=2, default=str), encoding='utf-8')
        raise RuntimeError(f'{stage}: HTTP {response.status_code}; no completed query results; status={result.get("status")}; see Error_Logs')
    print(f'Database {db_id} | {stage} | HTTP {response.status_code} | rows: {len(data["rows"])}')
    if data.get('rows_truncated') or result.get('rows_truncated'):
        raise RuntimeError(f'{stage}: Metabase truncated results')
    return pd.DataFrame(data['rows'], columns=[c['name'] for c in data['cols']])


def detect_schema(headers, db_id):
    df = execute_sql(headers, db_id, "SELECT table_name FROM information_schema.tables WHERE table_schema = 'public'", 'schema')
    tables = set(df['table_name'])
    a = {'Lead', 'Disbursal'} <= tables
    b = {'users', 'loans', 'disbursements', 'utm_tracking'} <= tables
    if a and b:
        return 'AMBIGUOUS'
    return 'In-House' if a else '8byte' if b else 'UNKNOWN'


def log_row(db, schema, status, rows=0, error=''):
    return dict(zip(LOG_COLUMNS, [db['id'], db['name'], schema, status, rows, str(error)[:30000]]))


def export_frame(df, path):
    df.to_csv(path.with_suffix('.csv'), index=False, encoding='utf-8-sig')
    if len(df) <= 1048575:
        df.to_excel(path.with_suffix('.xlsx'), index=False)


def process_database(headers, db):
    db_id, name = db['id'], db['name']
    schema = 'UNKNOWN'
    try:
        schema = detect_schema(headers, db_id)
        if schema not in ('In-House', '8byte'):
            return None, log_row(db, schema, 'SKIPPED', error='Schema not uniquely identified')
        sql = INHOUSE_SQL if schema == 'In-House' else EIGHTBYTE_SQL
        df = execute_sql(headers, db_id, sql, 'report')
        df.insert(0, 'brand_name', name)
        df.insert(1, 'database_id', db_id)
        df.insert(2, 'platform', schema)
        expected = ['brand_name', 'database_id', 'platform', 'database_name', 'source', 'report_date', 'total_leads', 'hard_reject', 'total_disbursed', 'total_disbursed_loan_amount']
        df = df[expected]
        if (pd.to_numeric(df['hard_reject']) > pd.to_numeric(df['total_leads'])).any():
            raise ValueError('Hard reject count exceeds total leads')
        safe_name = re.sub(r'[^\w .-]', '_', name).strip(' .') or 'Database'
        export_frame(df, BRAND_DIR / f'{safe_name}_{db_id}')
        return df, log_row(db, schema, 'SUCCESS', len(df))
    except Exception as exc:
        return None, log_row(db, schema, 'FAILED', error=exc)


# Exact source matching, ignoring case and surrounding whitespace.
WHATSAPP_SOURCES = {s.lower() for s in (
    'LUNEX_WHATSAPP_ST', 'LUNEX_WHATSAPP', 'LUNEX_WHATSAPP_A',
    'LUNEX_WHATSAPP_HR', 'LUNEX_Whatsapp', 'ASH', 'GOOGLE_S',
    'GOOGLE_W', 'GOOGLE_WE', 'LUNEX_A0001', 'LUNEX_M0001',
    'LUNEX_S0001', 'LUNEX_WA', 'LUNEX_FGM',
)}
SMS_SOURCES = {s.lower() for s in (
    'LUNEX_DL', 'LUNEX_30', 'SQUID_1000', 'DUNIYA_MU', 'LUNEX',
    'Duniya_SL', 'Duniya_2.0', 'sms', 'chatgpt.com', 'Snappaisa_MU',
    'Snappaisa_DL', 'Snappaisa2.0', 'Toofan_FS', 'salarysetu2.0',
)}
assert not WHATSAPP_SOURCES & SMS_SOURCES
METRICS = ['total_leads', 'hard_reject', 'total_disbursed', 'total_disbursed_loan_amount']


def add_conversion(df):
    df = df.copy()
    for col in METRICS:
        df[col] = pd.to_numeric(df[col], errors='raise').fillna(0)
    df['conversion'] = df['total_disbursed'].div(df['total_leads'].where(df['total_leads'] != 0)).fillna(0)
    return df


def channel_reports(combined):
    data = add_conversion(combined)
    source = data['source'].astype('string').str.strip().str.lower()
    data['channel'] = 'Other'
    data.loc[source.isin(WHATSAPP_SOURCES), 'channel'] = 'WhatsApp'
    data.loc[source.isin(SMS_SOURCES), 'channel'] = 'SMS'
    reports = {}
    summary = []
    for channel in ('WhatsApp', 'SMS'):
        selected = data.loc[data['channel'] == channel]
        daily = selected.groupby(['brand_name', 'database_id', 'platform', 'database_name', 'report_date'], dropna=False, as_index=False)[METRICS].sum()
        reports[channel] = add_conversion(daily).sort_values(['brand_name', 'report_date', 'database_id'])
        summary.append({'channel': channel, **selected[METRICS].sum().to_dict()})
    return reports, add_conversion(pd.DataFrame(summary))


def export_channel_reports(combined, logs, output_dir):
    from openpyxl.styles import Font, PatternFill
    reports, summary = channel_reports(combined)
    frames = {'Combined': add_conversion(combined), **reports, 'Channel Summary': summary, 'Errors': logs.loc[logs['Status'] == 'FAILED']}
    for name, frame in {**reports, 'Channel_Summary': summary}.items():
        frame.to_csv(output_dir / f'{name}_Report.csv', index=False, encoding='utf-8-sig')
    with pd.ExcelWriter(output_dir / 'Combined_Channel_Report.xlsx', engine='openpyxl') as writer:
        for name, frame in frames.items():
            if len(frame) > 1048575:
                raise ValueError(f'{name} exceeds Excel row limit; use CSV exports')
            frame.to_excel(writer, sheet_name=name, index=False)
            ws = writer.sheets[name]
            ws.freeze_panes = 'A2'
            ws.auto_filter.ref = ws.dimensions
            for cell in ws[1]:
                cell.font = Font(bold=True, color='FFFFFF')
                cell.fill = PatternFill('solid', fgColor='17365D')
                ws.column_dimensions[cell.column_letter].width = max(16, min(36, len(str(cell.value)) + 4))
            if 'conversion' in frame.columns:
                for row in ws.iter_rows(min_row=2, min_col=frame.columns.get_loc('conversion') + 1, max_col=frame.columns.get_loc('conversion') + 1):
                    row[0].number_format = '0.00%'
    print('WhatsApp and SMS channel reports exported. CSV conversion is a decimal ratio (0.025 = 2.50%).')


def main():
    if not all([BASE_URL, EMAIL, PASSWORD]):
        raise ValueError('Missing Metabase credentials in .env')
    if BASE_URL.startswith('http://'):
        print('WARNING: HTTP is unencrypted. Use an approved secure network or HTTPS.')
    BRAND_DIR.mkdir(parents=True, exist_ok=True)
    ERROR_DIR.mkdir(parents=True, exist_ok=True)
    print('Connecting to Metabase...')
    response = requests.post(f'{BASE_URL}/api/session', json={'username': EMAIL, 'password': PASSWORD}, timeout=30, allow_redirects=False)
    if response.status_code != 200:
        raise RuntimeError(f'Login failed: HTTP {response.status_code}')
    headers = {'X-Metabase-Session': response.json()['id'], 'Content-Type': 'application/json'}
    print('Metabase connected successfully!')
    response = requests.get(f'{BASE_URL}/api/database', headers=headers, timeout=60)
    response.raise_for_status()
    databases = response.json()['data']
    selected, logs, results = [], [], []
    for db in databases:
        if TEST_MODE and db['id'] != TEST_DATABASE_ID:
            continue
        if db['id'] in EXCLUDED_IDS:
            logs.append(log_row(db, '', 'SKIPPED', error='Excluded test DB'))
        elif db.get('engine') != 'postgres':
            logs.append(log_row(db, '', 'SKIPPED', error='Unsupported engine'))
        elif not TEST_MODE and INCLUDED_IDS and db['id'] not in INCLUDED_IDS:
            logs.append(log_row(db, '', 'SKIPPED', error='Not on approved database list'))
        else:
            selected.append(db)
    print(f'Total databases: {len(databases)} | Selected: {len(selected)}')
    print(f'Report period: {start} to {end} (exclusive)')
    if not TEST_MODE and not INCLUDED_IDS:
        print('WARNING: Production/legacy mapping not verified. Combined results may double count brands.')
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
        futures = [executor.submit(process_database, headers, db) for db in selected]
        for i, future in enumerate(as_completed(futures), 1):
            df, log = future.result()
            logs.append(log)
            if df is not None:
                results.append(df)
            print(f"[{i}/{len(selected)}] {log['Database_Name']} | {log['Schema']} | {log['Status']} | Rows: {log['Rows']}")
            if log['Error']:
                print('  Details:', log['Error'])
    log_df = pd.DataFrame(logs, columns=LOG_COLUMNS).sort_values('Database_ID')
    log_df.to_excel(OUTPUT_DIR / 'Execution_Log.xlsx', index=False)
    failed = log_df[log_df['Status'] == 'FAILED']
    if not failed.empty:
        failed.to_excel(OUTPUT_DIR / 'Failed_Databases.xlsx', index=False)
    if results:
        combined = pd.concat(results, ignore_index=True).sort_values(['brand_name', 'report_date', 'source'])
        export_frame(combined, OUTPUT_DIR / 'Combined_Report')
        export_channel_reports(combined, log_df, OUTPUT_DIR)
        print(f'Total exported rows: {len(combined)}')
    print('\nBULK EXPORT FINISHED')
    for status in ('SUCCESS', 'FAILED', 'SKIPPED'):
        print(f"{status}: {(log_df['Status'] == status).sum()}")
    print(f'Reports saved in: {OUTPUT_DIR}')


if __name__ == '__main__':
    main()
