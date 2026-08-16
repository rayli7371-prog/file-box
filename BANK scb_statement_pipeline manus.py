#!/usr/bin/env python3
"""SCB consolidated-statement pipeline — one reusable end-to-end file.

This pipeline turns scanned Shanghai Commercial Bank consolidated statements into
an audited four-tab Excel workbook for two specified ledgers: HKD CHECKING and
USD SAVINGS. It consolidates all previous process stages:

  1. Render scanned PDF pages and OCR their statement-date headers.
  2. Group consecutive pages into individual monthly statements.
  3. Extract target-account transactions from every statement using vision.
  4. Reconcile extracted deposits, withdrawals, and B/F-to-C/F balances.
  5. Re-extract only failed account ledgers using the printed totals as controls.
  6. Generate a four-tab workbook with live monthly formulas and audit checks.

Example:
  python3 scb_statement_pipeline.py \
    --input /path/to/statement-part-1.pdf /path/to/statement-part-2.pdf \
    --start 2025-04-01 --end 2026-03-31 \
    --company "HOI FU TRADING CO." \
    --work-dir /path/to/scb_run \
    --output /path/to/SCB_HOI_FU_FY2025_2026.xlsx

Requirements:
  sudo apt-get install tesseract-ocr poppler-utils
  sudo pip3 install openai openpyxl
  Environment variables OPENAI_API_KEY and OPENAI_API_BASE must be available.

Use --resume after an interruption. Use --build-only to build a workbook from
existing extraction JSON files in the work directory without calling vision
extraction again.
"""

from __future__ import annotations

import argparse
import base64
import calendar
import json
import os
import re
import shutil
import subprocess
import sys
import time
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from typing import Iterable

from openai import OpenAI
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

MONEY_FMT = '_-#,##0.00_-;[Red](#,##0.00);"-"'
MONTHS = {
    'JAN': 1, 'FEB': 2, 'MAR': 3, 'APR': 4, 'MAY': 5, 'JUN': 6,
    'JUL': 7, 'AUG': 8, 'SEP': 9, 'OCT': 10, 'NOV': 11, 'DEC': 12,
}


@dataclass(frozen=True)
class AccountSpec:
    label: str
    account_type: str
    account_number: str
    currency: str


@dataclass(frozen=True)
class PageGroup:
    group_id: str
    statement_date: date
    pages: tuple[Path, ...]


@dataclass(frozen=True)
class Txn:
    txn_date: date
    txn_type: str
    amount: float
    description: str


@dataclass(frozen=True)
class Statement:
    statement_date: date
    account_type: str
    account_number: str
    currency: str
    bf_date: date
    bf_balance: float
    printed_closing: float
    printed_total_deposit: float
    printed_total_withdrawal: float
    txns: tuple[Txn, ...]


# ---------------------------------------------------------------------------
# General utilities
# ---------------------------------------------------------------------------

def parse_iso_date(value: str) -> date:
    return datetime.strptime(value, '%Y-%m-%d').date()


def as_money(value: object) -> Decimal:
    return Decimal(str(value)).quantize(Decimal('0.01'))


def fmt_money(value: Decimal | float) -> str:
    return f'{Decimal(str(value)):,.2f}'


def month_floor(value: date) -> date:
    return date(value.year, value.month, 1)


def next_month(value: date) -> date:
    return date(value.year + (value.month == 12), 1 if value.month == 12 else value.month + 1, 1)


def month_range(start: date, end: date) -> list[date]:
    current = month_floor(start)
    last = month_floor(end)
    result: list[date] = []
    while current <= last:
        result.append(current)
        current = next_month(current)
    return result


def run_checked(command: list[str], context: str) -> subprocess.CompletedProcess[str]:
    try:
        return subprocess.run(command, check=True, capture_output=True, text=True)
    except FileNotFoundError as exc:
        raise RuntimeError(f'{context}: required program not found: {command[0]}') from exc
    except subprocess.CalledProcessError as exc:
        details = (exc.stderr or exc.stdout or '').strip()
        raise RuntimeError(f'{context} failed: {details}') from exc


def require_environment() -> None:
    missing = [name for name in ('OPENAI_API_KEY', 'OPENAI_API_BASE') if not os.environ.get(name)]
    if missing:
        raise RuntimeError('Missing environment variable(s): ' + ', '.join(missing))


# ---------------------------------------------------------------------------
# Stage 1 — render PDFs, OCR page headers, and group statements
# ---------------------------------------------------------------------------

def render_pdfs(pdf_paths: list[Path], images_dir: Path, resume: bool) -> list[Path]:
    images_dir.mkdir(parents=True, exist_ok=True)
    pages: list[Path] = []
    for pdf_index, pdf in enumerate(pdf_paths, 1):
        if not pdf.exists():
            raise FileNotFoundError(f'Input PDF not found: {pdf}')
        prefix = images_dir / f'pdf{pdf_index:02d}-page'
        existing = sorted(images_dir.glob(f'pdf{pdf_index:02d}-page-*.png'))
        if not (resume and existing):
            for stale in existing:
                stale.unlink()
            run_checked(
                ['pdftoppm', '-r', '300', '-png', str(pdf), str(prefix)],
                f'Rendering {pdf.name}',
            )
            existing = sorted(images_dir.glob(f'pdf{pdf_index:02d}-page-*.png'))
        if not existing:
            raise RuntimeError(f'No pages were rendered from {pdf.name}')
        pages.extend(existing)
    return pages


def ocr_page_header(page: Path) -> str:
    result = run_checked(['tesseract', str(page), 'stdout', '-l', 'eng', '--psm', '6'], f'OCR {page.name}')
    return result.stdout.upper()


def find_statement_date(ocr_text: str) -> date | None:
    # SCB headers use forms such as "31 OCT 2025". OCR punctuation/spacing varies.
    matches = re.findall(
        r'\b([0-3]?\d)\s*(JAN|FEB|MAR|APR|MAY|JUN|JUL|AUG|SEP|OCT|NOV|DEC)\s*(20\d{2})\b',
        ocr_text,
    )
    for day_text, month_text, year_text in matches:
        try:
            return date(int(year_text), MONTHS[month_text], int(day_text))
        except ValueError:
            continue
    return None


def group_statement_pages(pages: list[Path], work_dir: Path, resume: bool) -> list[PageGroup]:
    map_path = work_dir / 'header_date_map.json'
    if resume and map_path.exists():
        data = json.loads(map_path.read_text(encoding='utf-8'))
        date_map = {Path(key): (parse_iso_date(value) if value else None) for key, value in data.items()}
    else:
        date_map: dict[Path, date | None] = {}
        for index, page in enumerate(pages, 1):
            print(f'[header {index}/{len(pages)}] {page.name}', flush=True)
            date_map[page] = find_statement_date(ocr_page_header(page))
        map_path.write_text(
            json.dumps({str(key): value.isoformat() if value else None for key, value in date_map.items()}, indent=2) + '\n',
            encoding='utf-8',
        )

    groups: list[PageGroup] = []
    current_date: date | None = None
    current_pages: list[Path] = []
    for page in pages:
        detected = date_map.get(page)
        if detected is not None and current_date is not None and detected != current_date:
            groups.append(PageGroup(f'S{len(groups) + 1:03d}_{current_date.isoformat()}', current_date, tuple(current_pages)))
            current_pages = []
        if detected is not None:
            current_date = detected
        if current_date is None:
            raise RuntimeError(f'Cannot identify a statement date on or before {page.name}. Review the scan or header OCR.')
        current_pages.append(page)
    if current_date is not None and current_pages:
        groups.append(PageGroup(f'S{len(groups) + 1:03d}_{current_date.isoformat()}', current_date, tuple(current_pages)))
    if not groups:
        raise RuntimeError('No statement groups were identified.')
    return groups


# ---------------------------------------------------------------------------
# Stage 2 — visual extraction and deterministic reconciliation
# ---------------------------------------------------------------------------

def image_data_url(page: Path) -> str:
    encoded = base64.b64encode(page.read_bytes()).decode('ascii')
    return f'data:image/png;base64,{encoded}'


def extraction_prompt(statement_date: date, accounts: list[AccountSpec], controls: dict[str, dict] | None = None) -> str:
    account_lines = '\n'.join(
        f'- {account.label}: {account.account_type} account {account.account_number}, currency {account.currency}'
        for account in accounts
    )
    controls_text = ''
    if controls:
        items: list[str] = []
        for currency, source in controls.items():
            items.append(
                f'{currency} expected controls: B/F {source.get("bf_balance")}; deposits {source.get("printed_total_deposit")}; '
                f'withdrawals {source.get("printed_total_withdrawal")}; closing {source.get("printed_closing")}.'
            )
        controls_text = '\n\nReconciliation controls from the printed statement (must match exactly):\n' + '\n'.join(items)

    return f'''Extract exact transaction data from all supplied scanned SCB consolidated-statement pages dated {statement_date.isoformat()}.

Extract ONLY the following target ledgers. Ignore every other currency/sub-ledger.
{account_lines}

For each target ledger, capture the B/F date and balance; every transaction in original statement order; the printed C/F/closing balance; and the printed TRANSACTION TOTAL deposits and withdrawals. A wrapped transaction description must be concatenated with its reference number. Do not treat B/F, C/F, or transaction total rows as transactions. Classify money in as DEP and money out as WDR; every amount must be positive. Dates must be ISO YYYY-MM-DD.
{controls_text}

Return JSON only, without Markdown, in this exact shape:
{{
  "statement_date": "YYYY-MM-DD",
  "accounts": [
    {{
      "account_type": "CHECKING or SAVINGS",
      "account_number": "string",
      "currency": "HKD or USD",
      "bf_date": "YYYY-MM-DD",
      "bf_balance": number,
      "printed_closing": number,
      "printed_total_deposit": number,
      "printed_total_withdrawal": number,
      "transactions": [{{"date":"YYYY-MM-DD","type":"DEP or WDR","amount":number,"description":"string"}}]
    }}
  ]
}}'''


def request_extraction(client: OpenAI, group: PageGroup, accounts: list[AccountSpec], model: str, controls: dict[str, dict] | None = None) -> dict:
    content: list[dict] = [{'type': 'text', 'text': extraction_prompt(group.statement_date, accounts, controls)}]
    for page in group.pages:
        content.append({'type': 'image_url', 'image_url': {'url': image_data_url(page), 'detail': 'high'}})
    kwargs: dict = {
        'model': model,
        'messages': [
            {'role': 'system', 'content': 'You are an audit-grade bank statement extractor. Output exact JSON only.'},
            {'role': 'user', 'content': content},
        ],
        'max_completion_tokens': 30000,
    }
    if model == 'gpt-5':
        kwargs['extra_body'] = {'reasoning': {'effort': 'medium'}}
    response = client.chat.completions.create(**kwargs)
    message = response.choices[0].message.content if response.choices else None
    if not message:
        raise RuntimeError(f'No extraction content returned for {group.group_id}: {response.model_dump_json()}')
    cleaned = message.strip()
    if cleaned.startswith('```json'):
        cleaned = cleaned[7:]
    elif cleaned.startswith('```'):
        cleaned = cleaned[3:]
    if cleaned.endswith('```'):
        cleaned = cleaned[:-3]
    result = json.loads(cleaned.strip())
    return result


def validate_account(account: dict, expected: AccountSpec) -> tuple[bool, str]:
    required = {'account_type', 'account_number', 'currency', 'bf_date', 'bf_balance', 'printed_closing', 'printed_total_deposit', 'printed_total_withdrawal', 'transactions'}
    missing = required - set(account)
    if missing:
        return False, f'Missing fields: {", ".join(sorted(missing))}'
    if account['account_number'] != expected.account_number or account['currency'] != expected.currency:
        return False, 'Returned account number or currency does not match the expected target ledger.'
    try:
        deposits = sum((as_money(item['amount']) for item in account['transactions'] if item['type'] == 'DEP'), Decimal('0'))
        withdrawals = sum((as_money(item['amount']) for item in account['transactions'] if item['type'] == 'WDR'), Decimal('0'))
        walked = as_money(account['bf_balance']) + deposits - withdrawals
        printed_deposit = as_money(account['printed_total_deposit'])
        printed_withdrawal = as_money(account['printed_total_withdrawal'])
        printed_close = as_money(account['printed_closing'])
        for item in account['transactions']:
            if item['type'] not in {'DEP', 'WDR'}:
                return False, f'Unknown transaction classification: {item["type"]}'
            parse_iso_date(item['date'])
            if as_money(item['amount']) <= 0:
                return False, 'Non-positive transaction amount returned.'
    except (KeyError, ValueError, ArithmeticError) as exc:
        return False, f'Invalid value: {exc}'
    passed = deposits == printed_deposit and withdrawals == printed_withdrawal and walked == printed_close
    detail = (
        f'deposit extracted={fmt_money(deposits)} printed={fmt_money(printed_deposit)}; '
        f'withdrawal extracted={fmt_money(withdrawals)} printed={fmt_money(printed_withdrawal)}; '
        f'walked closing={fmt_money(walked)} printed={fmt_money(printed_close)}'
    )
    return passed, detail


def extract_and_reconcile(groups: list[PageGroup], accounts: list[AccountSpec], extractions_dir: Path, resume: bool) -> list[Path]:
    require_environment()
    extractions_dir.mkdir(parents=True, exist_ok=True)
    client = OpenAI(api_key=os.environ['OPENAI_API_KEY'], base_url=os.environ['OPENAI_API_BASE'])
    output_paths: list[Path] = []

    for index, group in enumerate(groups, 1):
        out_path = extractions_dir / f'{group.group_id}.json'
        output_paths.append(out_path)
        if resume and out_path.exists():
            print(f'[resume {index}/{len(groups)}] {group.group_id}', flush=True)
            continue
        print(f'[extract {index}/{len(groups)}] {group.group_id} ({len(group.pages)} pages)', flush=True)
        last_error: Exception | None = None
        for attempt in range(3):
            try:
                result = request_extraction(client, group, accounts, 'gpt-5-mini')
                found = {item.get('currency'): item for item in result.get('accounts', [])}
                failures: list[tuple[AccountSpec, str]] = []
                for account in accounts:
                    if account.currency not in found:
                        failures.append((account, 'Target account was not returned.'))
                    else:
                        ok, detail = validate_account(found[account.currency], account)
                        if not ok:
                            failures.append((account, detail))
                if not failures:
                    out_path.write_text(json.dumps(result, indent=2, ensure_ascii=False) + '\n', encoding='utf-8')
                    print(f'  [pass] all target ledgers reconcile', flush=True)
                    break

                # Preserve any initially correct ledger. Re-read only ledger(s) that failed.
                for account, detail in failures:
                    print(f'  [correct] {account.currency}: {detail}', flush=True)
                    prior = found.get(account.currency, {})
                    corrected_result = request_extraction(client, group, [account], 'gpt-5', {account.currency: prior})
                    candidates = corrected_result.get('accounts', [])
                    corrected = next(
                        (item for item in candidates if item.get('currency') == account.currency and item.get('account_number') == account.account_number),
                        None,
                    )
                    if corrected is None:
                        raise RuntimeError(f'Correction returned no expected {account.currency} ledger.')
                    ok, corrected_detail = validate_account(corrected, account)
                    if not ok:
                        raise RuntimeError(f'Correction did not reconcile for {account.currency}: {corrected_detail}')
                    found[account.currency] = corrected
                    print(f'  [pass] corrected {account.currency}', flush=True)
                result['accounts'] = [found[account.currency] for account in accounts]
                out_path.write_text(json.dumps(result, indent=2, ensure_ascii=False) + '\n', encoding='utf-8')
                break
            except Exception as exc:
                last_error = exc
                print(f'  [retry] attempt {attempt + 1}/3: {exc}', flush=True)
                time.sleep(3 * (attempt + 1))
        else:
            raise RuntimeError(f'Extraction failed for {group.group_id}') from last_error
    return output_paths


def load_statements(extractions_dir: Path, account: AccountSpec) -> list[Statement]:
    statements: list[Statement] = []
    for path in sorted(extractions_dir.glob('*.json')):
        data = json.loads(path.read_text(encoding='utf-8'))
        for item in data.get('accounts', []):
            if item.get('account_number') != account.account_number or item.get('currency') != account.currency:
                continue
            valid, detail = validate_account(item, account)
            if not valid:
                raise RuntimeError(f'Reconciliation failure in {path.name} ({account.currency}): {detail}')
            statements.append(
                Statement(
                    statement_date=parse_iso_date(data['statement_date']),
                    account_type=item['account_type'],
                    account_number=item['account_number'],
                    currency=item['currency'],
                    bf_date=parse_iso_date(item['bf_date']),
                    bf_balance=float(item['bf_balance']),
                    printed_closing=float(item['printed_closing']),
                    printed_total_deposit=float(item['printed_total_deposit']),
                    printed_total_withdrawal=float(item['printed_total_withdrawal']),
                    txns=tuple(
                        Txn(parse_iso_date(txn['date']), txn['type'], float(txn['amount']), txn['description'])
                        for txn in item['transactions']
                    ),
                )
            )
    if not statements:
        raise RuntimeError(f'No {account.currency} target-account extraction files found in {extractions_dir}')
    return sorted(statements, key=lambda item: item.statement_date)


# ---------------------------------------------------------------------------
# Stage 3 — four-tab workbook with live formulas and audit checks
# ---------------------------------------------------------------------------

def styles():
    thin = Side(style='thin', color='BFBFBF')
    return {
        'header_font': Font(name='Calibri', size=11, bold=True, color='FFFFFF'),
        'header_fill': PatternFill('solid', fgColor='305496'),
        'body_font': Font(name='Calibri', size=11, color='000000'),
        'bf_font': Font(name='Calibri', size=11, bold=True, italic=True, color='000000'),
        'input_font': Font(name='Calibri', size=11, color='0000FF'),
        'total_font': Font(name='Calibri', size=11, bold=True, color='000000'),
        'total_fill': PatternFill('solid', fgColor='D9E1F2'),
        'bf_fill': PatternFill('solid', fgColor='F2F2F2'),
        'warning_font': Font(name='Calibri', size=10, italic=True, color='9C6500'),
        'warning_fill': PatternFill('solid', fgColor='FFF2CC'),
        'box': Border(left=thin, right=thin, top=thin, bottom=thin),
        'center': Alignment(horizontal='center', vertical='center', wrap_text=True),
        'right': Alignment(horizontal='right', vertical='center'),
        'left': Alignment(horizontal='left', vertical='center', wrap_text=True),
    }


def apply(cell, *, font=None, fill=None, alignment=None, border=None, number_format=None):
    if font is not None:
        cell.font = font
    if fill is not None:
        cell.fill = fill
    if alignment is not None:
        cell.alignment = alignment
    if border is not None:
        cell.border = border
    if number_format is not None:
        cell.number_format = number_format


def in_period_statements(statements: list[Statement], start: date, end: date) -> list[Statement]:
    return [item for item in statements if start <= item.statement_date <= end]


def anchor_for_end(statements: list[Statement], end: date) -> Statement | None:
    candidates = [item for item in statements if item.bf_date == end and item.statement_date > end]
    return min(candidates, key=lambda item: item.statement_date) if candidates else None


def build_transaction_sheet(wb: Workbook, statements: list[Statement], company: str, bank: str, start: date, end: date, account: AccountSpec) -> None:
    s = styles()
    ws = wb.create_sheet(f'Transactions - {account.label}')
    ws['A1'] = f'{company} - {bank} - {account.label} ({account.account_number}, {account.currency})'
    ws['A1'].font = Font(name='Calibri', size=13, bold=True)
    ws.merge_cells('A1:E1')
    ws['A1'].alignment = s['center']
    ws['A2'] = (
        f'Requested period: {start.strftime("%d %b %Y")}–{end.strftime("%d %b %Y")}. '
        'One row per source-statement line item; each statement starts at its printed B/F balance.'
    )
    ws['A2'].font = Font(name='Calibri', size=9, italic=True, color='595959')
    ws.merge_cells('A2:E2')
    ws['A2'].alignment = s['center']
    headers = ['Date', 'Transaction Details', f'Deposit ({account.currency})', f'Withdrawal ({account.currency})', f'Balance ({account.currency})']
    for col, header in enumerate(headers, 1):
        apply(ws.cell(4, col, header), font=s['header_font'], fill=s['header_fill'], alignment=s['center'], border=s['box'])

    row = 5
    for statement in statements:
        ws.cell(row, 1, f'Statement dated {statement.statement_date.strftime("%d %b %Y")}')
        apply(ws.cell(row, 1), font=Font(name='Calibri', size=10, bold=True, color='305496'), alignment=s['left'])
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
        row += 1
        running = as_money(statement.bf_balance)
        values = [statement.bf_date, 'B/F BALANCE', None, None, float(running)]
        for col, value in enumerate(values, 1):
            cell = ws.cell(row, col, value)
            apply(cell, font=s['bf_font'] if col < 3 else s['body_font'], fill=s['bf_fill'], alignment=s['center'] if col == 1 else (s['right'] if col >= 3 else s['left']), border=s['box'], number_format='dd mmm yyyy' if col == 1 else (MONEY_FMT if col >= 3 else None))
        row += 1
        for txn in statement.txns:
            running += as_money(txn.amount) if txn.txn_type == 'DEP' else -as_money(txn.amount)
            values = [txn.txn_date, txn.description, txn.amount if txn.txn_type == 'DEP' else None, txn.amount if txn.txn_type == 'WDR' else None, float(running)]
            for col, value in enumerate(values, 1):
                cell = ws.cell(row, col, value)
                apply(cell, font=s['body_font'], alignment=s['center'] if col == 1 else (s['right'] if col >= 3 else s['left']), border=s['box'], number_format='dd mmm yyyy' if col == 1 else (MONEY_FMT if col >= 3 else None))
            row += 1
    for column, width in {'A': 14, 'B': 58, 'C': 18, 'D': 20, 'E': 20}.items():
        ws.column_dimensions[column].width = width
    ws.freeze_panes = 'A5'
    ws.sheet_view.showGridLines = False


def build_summary_sheet(wb: Workbook, statements: list[Statement], all_statements: list[Statement], company: str, bank: str, start: date, end: date, account: AccountSpec) -> None:
    s = styles()
    ws = wb.create_sheet(f'Monthly Summary - {account.label}')
    transaction_tab = f'Transactions - {account.label}'
    months = month_range(start, end)
    month_to_statement = {month_floor(item.statement_date): item for item in statements}
    first_source_month = min(month_to_statement) if month_to_statement else None
    end_anchor = anchor_for_end(all_statements, end)

    ws['A1'] = f'{company} - {bank} - {account.label} ({account.account_number}, {account.currency}) - Monthly Summary'
    ws['A1'].font = Font(name='Calibri', size=13, bold=True)
    ws.merge_cells('A1:G1')
    ws['A1'].alignment = s['center']
    ws['A2'] = (
        'Live formulas calculate monthly deposit, withdrawal, net movement, and ending balance. '
        'Months without a supplied statement are retained but explicitly marked as unavailable; no transaction activity is inferred.'
    )
    ws['A2'].font = Font(name='Calibri', size=9, italic=True, color='595959')
    ws.merge_cells('A2:G2')
    ws['A2'].alignment = s['center']
    ws.row_dimensions[2].height = 32

    headers = ['Month', f'Beginning Balance ({account.currency})', f'Month Sum Deposit ({account.currency})', f'Month Sum Withdrawal ({account.currency})', f'Deposit − Withdrawal ({account.currency})', f'Ending Balance ({account.currency})', 'Source Coverage']
    for col, header in enumerate(headers, 1):
        apply(ws.cell(4, col, header), font=s['header_font'], fill=s['header_fill'], alignment=s['center'], border=s['box'])

    audit_source_rows: list[tuple[int, date]] = []
    for row, month in enumerate(months, 5):
        ws.cell(row, 1, month.strftime('%b %Y'))
        apply(ws.cell(row, 1), font=s['body_font'], alignment=s['left'], border=s['box'])
        statement = month_to_statement.get(month)
        if first_source_month is None or month < first_source_month:
            for col in range(2, 7):
                apply(ws.cell(row, col), font=s['warning_font'], fill=s['warning_fill'], alignment=s['right'], border=s['box'], number_format=MONEY_FMT)
            apply(ws.cell(row, 7, 'NO STATEMENT ACTIVITY SUPPLIED'), font=s['warning_font'], fill=s['warning_fill'], alignment=s['left'], border=s['box'])
            continue

        begin = ws.cell(row, 2)
        if month == first_source_month:
            assert statement is not None
            begin.value = statement.bf_balance
            begin.comment = Comment(f'Bank-printed B/F as at {statement.bf_date.strftime("%d %b %Y")} on the statement dated {statement.statement_date.strftime("%d %b %Y")}.', 'SCB pipeline')
            apply(begin, font=s['input_font'], alignment=s['right'], border=s['box'], number_format=MONEY_FMT)
        elif month == month_floor(end) and statement is None and end_anchor is not None:
            begin.value = end_anchor.bf_balance
            begin.comment = Comment(f'Anchor copied from the B/F as at {end.strftime("%d %b %Y")} printed on the supplied statement dated {end_anchor.statement_date.strftime("%d %b %Y")}.', 'SCB pipeline')
            apply(begin, font=s['input_font'], alignment=s['right'], border=s['box'], number_format=MONEY_FMT)
        else:
            begin.value = f'=F{row - 1}'
            apply(begin, font=s['body_font'], alignment=s['right'], border=s['box'], number_format=MONEY_FMT)

        y, m = month.year, month.month
        formulas = {
            3: f"=SUMIFS('{transaction_tab}'!C:C,'{transaction_tab}'!A:A,\">=\"&DATE({y},{m},1),'{transaction_tab}'!A:A,\"<\"&EDATE(DATE({y},{m},1),1))",
            4: f"=SUMIFS('{transaction_tab}'!D:D,'{transaction_tab}'!A:A,\">=\"&DATE({y},{m},1),'{transaction_tab}'!A:A,\"<\"&EDATE(DATE({y},{m},1),1))",
            5: f'=C{row}-D{row}',
            6: f'=B{row}+C{row}-D{row}',
        }
        for col, formula in formulas.items():
            apply(ws.cell(row, col, formula), font=s['body_font'], alignment=s['right'], border=s['box'], number_format=MONEY_FMT)
        if statement is not None:
            coverage = f'VERIFIED – statement dated {statement.statement_date.strftime("%d %b %Y")}'
        elif month == month_floor(end) and end_anchor is not None:
            coverage = f'ANCHOR ONLY – B/F printed on {end_anchor.statement_date.strftime("%d %b %Y")}'
        else:
            coverage = 'NO STATEMENT ACTIVITY SUPPLIED'
        apply(ws.cell(row, 7, coverage), font=s['body_font'], alignment=s['left'], border=s['box'])
        audit_source_rows.append((row, month))

    total_row = 5 + len(months)
    apply(ws.cell(total_row, 1, 'TOTAL (available activity)'), font=s['total_font'], fill=s['total_fill'], alignment=s['left'], border=s['box'])
    apply(ws.cell(total_row, 2), font=s['total_font'], fill=s['total_fill'], alignment=s['right'], border=s['box'])
    for col in (3, 4, 5):
        letter = get_column_letter(col)
        apply(ws.cell(total_row, col, f'=SUM({letter}5:{letter}{total_row - 1})'), font=s['total_font'], fill=s['total_fill'], alignment=s['right'], border=s['box'], number_format=MONEY_FMT)
    apply(ws.cell(total_row, 6, f'=F{total_row - 1}'), font=s['total_font'], fill=s['total_fill'], alignment=s['right'], border=s['box'], number_format=MONEY_FMT)
    apply(ws.cell(total_row, 7, 'Months without source activity are excluded.'), font=s['total_font'], fill=s['total_fill'], alignment=s['left'], border=s['box'])

    audit_label = total_row + 2
    apply(ws.cell(audit_label, 1, 'AUDIT CHECK (per month with a balance)'), font=s['header_font'], fill=s['header_fill'], alignment=s['left'], border=s['box'])
    ws.merge_cells(start_row=audit_label, start_column=1, end_row=audit_label, end_column=7)
    audit_header = audit_label + 1
    for col, header in enumerate(['Month', 'Beginning + Deposit − Withdrawal', 'Ending (per formula)', 'Difference', 'Audit Status', 'Source Coverage', ''], 1):
        apply(ws.cell(audit_header, col, header), font=s['header_font'], fill=s['header_fill'], alignment=s['center'], border=s['box'])

    pass_rows: list[int] = []
    for audit_row, (data_row, month) in enumerate(audit_source_rows, audit_header + 1):
        ws.cell(audit_row, 1, month.strftime('%b %Y'))
        apply(ws.cell(audit_row, 1), font=s['body_font'], alignment=s['left'], border=s['box'])
        for col, formula in {
            2: f'=B{data_row}+C{data_row}-D{data_row}',
            3: f'=F{data_row}',
            4: f'=B{audit_row}-C{audit_row}',
        }.items():
            apply(ws.cell(audit_row, col, formula), font=s['body_font'], alignment=s['right'], border=s['box'], number_format=MONEY_FMT)
        apply(ws.cell(audit_row, 5, f'=IF(ABS(D{audit_row})<0.01,"PASS","FAIL")'), font=s['body_font'], alignment=s['center'], border=s['box'])
        apply(ws.cell(audit_row, 6, f'=G{data_row}'), font=s['body_font'], alignment=s['left'], border=s['box'])
        apply(ws.cell(audit_row, 7), font=s['body_font'], alignment=s['left'], border=s['box'])
        pass_rows.append(audit_row)

    overall = audit_header + len(audit_source_rows) + 2
    apply(ws.cell(overall, 1, 'OVERALL'), font=s['total_font'], fill=s['total_fill'], alignment=s['left'], border=s['box'])
    for col in range(2, 5):
        apply(ws.cell(overall, col), font=s['total_font'], fill=s['total_fill'], alignment=s['right'], border=s['box'])
    checks = ','.join(f'E{row}="PASS"' for row in pass_rows) or 'TRUE'
    apply(ws.cell(overall, 5, f'=IF(AND({checks}),"ALL APPLICABLE MONTHS PASS","FAIL — see rows above")'), font=s['total_font'], fill=s['total_fill'], alignment=s['center'], border=s['box'])
    apply(ws.cell(overall, 6, 'Audit applies to rows with an available balance.',), font=s['total_font'], fill=s['total_fill'], alignment=s['left'], border=s['box'])
    apply(ws.cell(overall, 7), font=s['total_font'], fill=s['total_fill'], alignment=s['left'], border=s['box'])

    for column, width in {'A': 14, 'B': 22, 'C': 22, 'D': 22, 'E': 26, 'F': 21, 'G': 40}.items():
        ws.column_dimensions[column].width = width
    ws.freeze_panes = 'A5'
    ws.sheet_view.showGridLines = False


def build_workbook(hkd_all: list[Statement], usd_all: list[Statement], start: date, end: date, company: str, bank: str, hkd: AccountSpec, usd: AccountSpec, output: Path) -> None:
    hkd_period = in_period_statements(hkd_all, start, end)
    usd_period = in_period_statements(usd_all, start, end)
    if not hkd_period or not usd_period:
        raise RuntimeError('No in-period extracted statements found for one or both target accounts.')
    wb = Workbook()
    wb.remove(wb.active)
    build_transaction_sheet(wb, hkd_period, company, bank, start, end, hkd)
    build_summary_sheet(wb, hkd_period, hkd_all, company, bank, start, end, hkd)
    build_transaction_sheet(wb, usd_period, company, bank, start, end, usd)
    build_summary_sheet(wb, usd_period, usd_all, company, bank, start, end, usd)
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = 'auto'
    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)

    # Structural verification after write.
    check = load_workbook(output, data_only=False)
    expected = [f'Transactions - {hkd.label}', f'Monthly Summary - {hkd.label}', f'Transactions - {usd.label}', f'Monthly Summary - {usd.label}']
    if check.sheetnames != expected:
        raise RuntimeError('Workbook sheet-order verification failed.')
    for name in (f'Monthly Summary - {hkd.label}', f'Monthly Summary - {usd.label}'):
        if not any(str(check[name].cell(row, 5).value).startswith('=IF(AND(') for row in range(1, check[name].max_row + 1)):
            raise RuntimeError(f'Workbook audit-formula verification failed for {name}.')


# ---------------------------------------------------------------------------
# Stage 4 — audit report and command-line runner
# ---------------------------------------------------------------------------

def write_audit_report(extractions_dir: Path, accounts: list[AccountSpec], output: Path) -> None:
    rows: list[tuple[str, str, str, str]] = []
    for path in sorted(extractions_dir.glob('*.json')):
        data = json.loads(path.read_text(encoding='utf-8'))
        for account in accounts:
            item = next((entry for entry in data.get('accounts', []) if entry.get('currency') == account.currency and entry.get('account_number') == account.account_number), None)
            if item is None:
                raise RuntimeError(f'Audit report: {path.name} lacks {account.currency} target ledger.')
            valid, detail = validate_account(item, account)
            rows.append((data['statement_date'], account.label, account.currency, 'PASS' if valid else 'FAIL: ' + detail))
    lines = [
        '# SCB Statement-Extraction Reconciliation',
        '',
        '| Statement Date | Account | Currency | Status |',
        '| --- | --- | --- | --- |',
    ]
    for statement_date, label, currency, status in rows:
        lines.append(f'| {statement_date} | {label} | {currency} | {status} |')
    output.write_text('\n'.join(lines) + '\n', encoding='utf-8')


def parse_arguments() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description='End-to-end SCB scanned-statement extraction and workbook pipeline.')
    parser.add_argument('--input', nargs='*', type=Path, help='One or more SCB consolidated-statement PDF files, in any source order.')
    parser.add_argument('--start', required=True, type=parse_iso_date, help='First requested date, e.g. 2025-04-01.')
    parser.add_argument('--end', required=True, type=parse_iso_date, help='Last requested date, e.g. 2026-03-31.')
    parser.add_argument('--company', default='HOI FU TRADING CO.', help='Company name shown in workbook titles.')
    parser.add_argument('--bank', default='Shanghai Commercial Bank Ltd. (TEXACO ROAD branch)', help='Bank/branch title shown in workbook.')
    parser.add_argument('--hkd-account', default='345-82-05798-3', help='HKD checking account number.')
    parser.add_argument('--usd-account', default='345-28-03802-1', help='USD savings account number.')
    parser.add_argument('--work-dir', required=True, type=Path, help='Folder for reproducible rendered pages, OCR map, and extraction JSON.')
    parser.add_argument('--output', required=True, type=Path, help='Final .xlsx file path.')
    parser.add_argument('--resume', action='store_true', help='Reuse existing rendered pages and extracted statement JSON in work directory.')
    parser.add_argument('--build-only', action='store_true', help='Skip page rendering and AI extraction; build from existing extraction JSON in work directory.')
    args = parser.parse_args()
    if args.start > args.end:
        parser.error('--start cannot be later than --end.')
    if not args.build_only and not args.input:
        parser.error('--input is required unless --build-only is used.')
    return args


def main() -> None:
    args = parse_arguments()
    work_dir: Path = args.work_dir
    work_dir.mkdir(parents=True, exist_ok=True)
    hkd = AccountSpec('HKD Cheque', 'CHECKING', args.hkd_account, 'HKD')
    usd = AccountSpec('USD Savings', 'SAVINGS', args.usd_account, 'USD')
    accounts = [hkd, usd]
    extraction_dir = work_dir / 'extractions'

    if not args.build_only:
        image_dir = work_dir / 'rendered_pages'
        pages = render_pdfs(args.input, image_dir, args.resume)
        groups = group_statement_pages(pages, work_dir, args.resume)
        print(f'[info] identified {len(groups)} compiled statements', flush=True)
        extract_and_reconcile(groups, accounts, extraction_dir, args.resume)
    elif not extraction_dir.exists():
        # Convenience for upgrading an older run whose JSON subfolder was called llm_extractions.
        legacy = work_dir / 'llm_extractions'
        if legacy.exists():
            shutil.copytree(legacy, extraction_dir)
        else:
            raise RuntimeError(f'--build-only needs extraction JSON under {extraction_dir}')

    hkd_all = load_statements(extraction_dir, hkd)
    usd_all = load_statements(extraction_dir, usd)
    write_audit_report(extraction_dir, accounts, work_dir / 'reconciliation_report.md')
    build_workbook(hkd_all, usd_all, args.start, args.end, args.company, args.bank, hkd, usd, args.output)
    print(f'[ok] workbook: {args.output}')
    print(f'[ok] audit report: {work_dir / "reconciliation_report.md"}')


if __name__ == '__main__':
    main()
