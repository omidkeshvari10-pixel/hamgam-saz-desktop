# -*- coding: utf-8 -*-
"""Desktop processing core for Hamgam Saz OK."""
import os
import re
import tempfile
import zipfile
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

TRANS = str.maketrans({
    'ي':'ی','ى':'ی','ك':'ک','ؤ':'و','أ':'ا','إ':'ا','ۀ':'ه','ة':'ه',
    '۰':'0','۱':'1','۲':'2','۳':'3','۴':'4','۵':'5','۶':'6','۷':'7','۸':'8','۹':'9'
})

def norm(v):
    if v is None:
        return ''
    try:
        if pd.isna(v):
            return ''
    except (TypeError, ValueError):
        pass
    return re.sub(r'\s+', ' ', str(v).translate(TRANS)
                  .replace('\u200c', ' ').replace('\u200f', ' ').replace('\ufeff', ' ')).strip().lower()

def compact(v):
    return re.sub(r'\s+', '', norm(v))

def clean_text(v):
    if v is None:
        return ''
    try:
        if pd.isna(v):
            return ''
    except (TypeError, ValueError):
        pass
    s = str(v).replace('_x000D_', ' ').replace('\r', ' ').replace('\n', ' ')
    s = re.sub(r'[\x00-\x08\x0b\x0c\x0e-\x1f]', '', s)
    return re.sub(r'\s+', ' ', s).strip()

def code5(v):
    s = norm(v)
    s = re.sub(r'\.0+$', '', s)
    if not re.fullmatch(r'\d+', s) or int(s) == 0:
        return ''
    return s.zfill(5) if len(s) <= 5 else ''

def number(v):
    if v is None:
        return None
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(v, str) and not v.strip():
        return None
    if isinstance(v, (int, float)):
        try:
            return float(v)
        except (TypeError, ValueError):
            return None
    s = norm(v).replace(',', '').replace('٬', '').replace('٫', '.')
    s = re.sub(r'[^0-9.\-]', '', s)
    if not s:
        return None
    if re.fullmatch(r'\d{1,3}(?:\.\d{3})+', s):
        s = s.replace('.', '')
    elif s.count('.') > 1:
        s = s.replace('.', '')
    try:
        return float(s)
    except ValueError:
        return None

def his_sale(v):
    """Normalize HIS sale price to Rials; some exports store thousands of Rials."""
    n = number(v)
    if n is None:
        return None
    return n * 1000 if 0 < abs(n) < 10000 else n

def clean_num(v):
    if v is None:
        return None
    return int(v) if float(v).is_integer() else v

HIS = {
    'code': ['کد ملی', 'كد ملي', 'کدملی', 'كدملی'],
    'drug': ['کد دارو', 'كد دارو'],
    'sale': ['قیمت فروش', 'قيمت فروش', 'قيمت فروش داروخانه'],
    'name': ['نام دارو', 'نام کالا', 'نام داروخانه'],
}
MDP = {
    'row': ['ردیف', 'رديف'],
    'code': ['کد ژنریک', 'کد ژنريک'],
    'name': ['عنوان', 'نام دارو', 'نام دارو/خدمت'],
    'form': ['شکل', 'فرم', 'شکل دارویی'],
    'dose': ['دوز', 'قدرت'],
    'subsidy': ['یارانه ارزی', 'يارانه ارزي'],
    'org_total': ['مبلغ سهم سازمان با احتساب یارانه ارزی', 'مبلغ سهم سازمان با احتساب يارانه ارزي'],
    'price': ['قیمت', 'قيمت'],
    'total': ['قیمت کل مورد در تعهد با احتساب یارانه ارزی', 'قیمت کل مورد درتعهد با احتساب یارانه ارزی', 'قيمت کل مورد درتعهد با احتساب يارانه ارزي'],
    'share': ['سهم سازمان'],
    'date': ['تاریخ اعمال', 'تاريخ اعمال'],
}

def _repair_xlsx_styles(source):
    """Repair malformed legacy Excel color values in a temporary copy only."""
    fd, target = tempfile.mkstemp(suffix='.xlsx')
    os.close(fd)
    try:
        with zipfile.ZipFile(source, 'r') as zin, zipfile.ZipFile(target, 'w', zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == 'xl/styles.xml':
                    xml = data.decode('utf-8')
                    def fix_rgb(match):
                        value = match.group(1).upper()
                        if re.fullmatch(r'[0-9A-F]{8}', value):
                            return 'rgb="' + value + '"'
                        if re.fullmatch(r'[0-9A-F]{6}', value):
                            return 'rgb="FF' + value + '"'
                        return 'rgb="FF000000"'
                    xml = re.sub(r'rgb="([^"]*)"', fix_rgb, xml)
                    data = xml.encode('utf-8')
                zout.writestr(item, data)
        return target
    except Exception:
        try:
            os.remove(target)
        except OSError:
            pass
        raise

def read_book(path):
    if Path(path).suffix.lower() == '.xls':
        return pd.read_excel(path, sheet_name=None, header=None, dtype=object, engine='xlrd')
    try:
        return pd.read_excel(path, sheet_name=None, header=None, dtype=object, engine='openpyxl')
    except (ValueError, KeyError) as exc:
        message = str(exc).lower()
        if 'stylesheet' not in message and 'color' not in message and 'argb' not in message:
            raise
        repaired = _repair_xlsx_styles(path)
        try:
            return pd.read_excel(repaired, sheet_name=None, header=None, dtype=object, engine='openpyxl')
        finally:
            try:
                os.remove(repaired)
            except OSError:
                pass

def locate(path, fields, required, label):
    for _sheet, df in read_book(path).items():
        for i in range(min(len(df), 60)):
            vals = [compact(x) for x in df.iloc[i].tolist()]
            cols = {}
            for key, aliases in fields.items():
                for alias in aliases:
                    a = compact(alias)
                    if a in vals:
                        cols[key] = vals.index(a)
                        break
            if all(key in cols for key in required):
                return df, i, cols
    raise ValueError(f'ستون‌های ضروری فایل {label} پیدا نشد: ' + '، '.join(required))

def load_his(path):
    df, head, cols = locate(path, HIS, ['code', 'drug', 'sale'], 'HIS')
    code_aliases = {compact(x) for x in HIS['code']}
    code_cols = [i for i, value in enumerate(df.iloc[head].tolist()) if compact(value) in code_aliases]
    items = []
    invalid = 0
    for _, row in df.iloc[head + 1:].iterrows():
        candidates = [row.iloc[i] for i in code_cols if i < len(row)]
        raw_code = next((value for value in candidates if code5(value)),
                        candidates[0] if candidates else row.iloc[cols['code']])
        code = code5(raw_code)
        if not code:
            if any(clean_text(value) for value in candidates):
                invalid += 1
            continue
        items.append({
            'code': code,
            'drug': clean_text(row.iloc[cols['drug']]),
            'sale': his_sale(row.iloc[cols['sale']]),
            'name': clean_text(row.iloc[cols['name']]) if 'name' in cols else '',
        })
    if not items:
        raise ValueError('هیچ ردیف معتبر با «کد ملی» پنج‌رقمی در فایل HIS پیدا نشد.')
    return items, invalid

def load_mdp(path):
    required = ['code', 'name', 'subsidy', 'org_total', 'price', 'total', 'share', 'date']
    df, head, cols = locate(path, MDP, required, 'MDP')
    headers = [clean_text(value) for value in df.iloc[head].tolist()]
    rows = []
    for _, row in df.iloc[head + 1:].iterrows():
        code = code5(row.iloc[cols['code']])
        if not code:
            continue
        rows.append({
            'code': code,
            'values': list(row.tolist()),
            'name': clean_text(row.iloc[cols['name']]),
            'price': number(row.iloc[cols['price']]),
            'total': number(row.iloc[cols['total']]),
        })
    if not rows:
        raise ValueError('در فایل MDP هیچ ردیف دارای کد ژنریک معتبر پیدا نشد.')
    return {'headers': headers, 'rows': rows, 'code_col_idx': cols['code'],
            'row_col_idx': cols.get('row')}

def write_report(his, mdp, path, invalid=0):
    headers = mdp['headers']
    mdp_rows = mdp['rows']
    code_col_idx = mdp['code_col_idx']
    row_col_idx = mdp['row_col_idx']
    by_code = {}
    for item in mdp_rows:
        by_code.setdefault(item['code'], []).append(item)

    wb = Workbook()
    ws = wb.active
    ws.title = 'گزارش همگام‌سازی'
    output_headers = list(headers)
    output_headers.insert(code_col_idx + 1, 'کد دارو')
    output_headers.extend(['قیمت فروش', 'گروه خاص'])
    ws.append(output_headers)

    unmatched = []
    counts = {'matched': 0, 'yellow': 0, 'red': 0, 'green': 0, 'special': 0}
    fills = {
        'yellow': PatternFill('solid', fgColor='FFFFF2CC'),
        'red': PatternFill('solid', fgColor='FFF4CCCC'),
        'green': PatternFill('solid', fgColor='FFD9EAD3'),
    }
    output_rows = []
    for item in his:
        matches = by_code.get(item['code'], [])
        if not matches:
            unmatched.append([item['code'], item['drug'], item['name'],
                              clean_num(item['sale']), 'کد ملی در MDP پیدا نشد'])
            continue
        for match in matches:
            sale = item['sale']
            total = match['total']
            special = None
            color = None
            if sale is not None and total is not None:
                if total > sale:
                    color = 'yellow'
                    counts['yellow'] += 1
                elif total < sale:
                    color = 'red'
                    counts['red'] += 1
                    special = match['price'] * 3 if match['price'] is not None else None
                    if special is not None:
                        counts['special'] += 1
                else:
                    color = 'green'
                    counts['green'] += 1

            row = list(match['values'])
            if len(row) < len(headers):
                row.extend([None] * (len(headers) - len(row)))
            row = row[:len(headers)]
            row[code_col_idx] = match['code']
            row.insert(code_col_idx + 1, item['drug'])
            row.extend([clean_num(sale), clean_num(special)])
            output_rows.append(((match.get('name') or '').strip().casefold(), row, color))
            counts['matched'] += 1

    output_rows.sort(key=lambda value: value[0])
    for sequence, (_, row, color) in enumerate(output_rows, start=1):
        if row_col_idx is not None:
            row[row_col_idx] = sequence
        ws.append(row)
        if color:
            for cell in ws[ws.max_row]:
                cell.fill = fills[color]

    header_fill = PatternFill('solid', fgColor='FF17365D')
    header_font = Font(name='Tahoma', bold=True, color='FFFFFFFF')
    thin = Side(style='hair', color='FFD9E1F2')
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions
    ws.row_dimensions[1].height = 38
    ws.sheet_view.rightToLeft = True
    ws.sheet_view.showGridLines = False
    widths = [10, 15, 18, 38, 42, 16, 22, 16, 30, 18, 34, 16, 18, 18, 18]
    for i in range(1, len(output_headers) + 1):
        ws.column_dimensions[get_column_letter(i)].width = widths[i - 1] if i <= len(widths) else 18
    sale_col = len(output_headers) - 1
    special_col = len(output_headers)
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            cell.border = Border(bottom=thin)
        row[sale_col - 1].number_format = '#,##0'
        row[special_col - 1].number_format = '#,##0'

    summary = wb.create_sheet('خلاصه گزارش')
    summary.append(['شاخص', 'مقدار'])
    stats = [
        ('ردیف‌های معتبر HIS', len(his)),
        ('ردیف‌های تطبیق‌یافته خروجی', counts['matched']),
        ('زرد؛ مبلغ تعهد بیشتر از قیمت فروش', counts['yellow']),
        ('قرمز؛ مبلغ تعهد کمتر از قیمت فروش', counts['red']),
        ('سبز؛ مبالغ برابر', counts['green']),
        ('ردیف‌های گروه خاص', counts['special']),
        ('کدهای HIS بدون تطبیق', len(unmatched)),
        ('کدهای نامعتبر/غیرقابل‌خواندن HIS', invalid),
    ]
    for item in stats:
        summary.append(list(item))
    for cell in summary[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center')
    summary.freeze_panes = 'A2'
    summary.column_dimensions['A'].width = 48
    summary.column_dimensions['B'].width = 20
    summary.sheet_view.rightToLeft = True
    summary.sheet_view.showGridLines = False

    no_match = wb.create_sheet('بدون تطبیق')
    no_match.append(['کد ژنریک (کد ملی HIS)', 'کد دارو HIS', 'نام دارو در HIS', 'قیمت فروش', 'علت'])
    for item in unmatched:
        no_match.append(item)
    for cell in no_match[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    no_match.freeze_panes = 'A2'
    no_match.auto_filter.ref = no_match.dimensions
    no_match.sheet_view.rightToLeft = True
    no_match.sheet_view.showGridLines = False
    for col, width in {'A': 22, 'B': 18, 'C': 38, 'D': 18, 'E': 32}.items():
        no_match.column_dimensions[col].width = width
    for row in no_match.iter_rows(min_row=2):
        row[3].number_format = '#,##0'
        for cell in row:
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    wb.save(path)
    return {**counts, 'unmatched': len(unmatched)}
