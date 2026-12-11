import re
import unicodedata
from datetime import date
from decimal import Decimal, InvalidOperation

from openpyxl import load_workbook
from docx import Document
from docx.shared import Inches, Pt


class CashReportError(Exception):
    pass


def norm(value):
    text = unicodedata.normalize('NFKC', str(value or '')).casefold()
    return re.sub(r'\s+', ' ', text).strip()


def parse_amount(value, label):
    if isinstance(value, bool) or value is None or isinstance(value, str):
        raise CashReportError(f'В отчёте кассы поле «{label}» пустое или содержит не числовое значение.')
    try:
        amount = Decimal(str(value))
        if not amount.is_finite() or amount < 0 or amount != amount.quantize(Decimal('0.01')):
            raise ValueError
        return amount.quantize(Decimal('0.01'))
    except (InvalidOperation, ValueError):
        raise CashReportError(f'В отчёте кассы поле «{label}» содержит некорректную сумму.')


def parse_manual(value, label):
    if not isinstance(value, str) or not re.fullmatch(r'\d+(?:[.,]\d{1,2})?', value.strip()):
        raise CashReportError(f'Укажите сумму «{label}» числом, с точностью до копеек.')
    return parse_amount(Decimal(value.strip().replace(',', '.')), label)


def read_summary(path):
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            if 'Сводка Итоги' not in wb.sheetnames:
                raise CashReportError('В файле не найден лист «Сводка Итоги».')
            ws = wb['Сводка Итоги']
            values = {}
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row or not row[0]:
                    continue
                key = norm(row[0])
                if key in values:
                    raise CashReportError(f'В сводке повторяется показатель «{row[0]}».')
                values[key] = row[1] if len(row) > 1 else None
            labels = {
                'pko': 'сумма дебиторки (всего внесено по клиентам)',
                'transfers': 'переводы на карту (безнал от клиентов)',
                'cash': 'факт (сдано наличкой за неделю)',
                'fuel': 'гсм (заправки за неделю)',
                'salary': 'зп, аванс',
            }
            result = {}
            for field, label in labels.items():
                if norm(label) not in values:
                    raise CashReportError(f'В сводке не найдена строка «{label}».')
                result[field] = parse_amount(values[norm(label)], label)
            return result
        finally:
            wb.close()
    except CashReportError:
        raise
    except Exception as exc:
        raise CashReportError('Не удалось прочитать Excel-отчёт: ' + str(exc))


def parse_iso_date(value, field):
    try:
        return date.fromisoformat(value)
    except (TypeError, ValueError):
        raise CashReportError(f'Укажите корректную дату: {field}.')


def build_data(summary, options):
    start = parse_iso_date(options.get('start'), 'начало недели')
    end = parse_iso_date(options.get('end'), 'конец недели')
    if end < start:
        raise CashReportError('Конец недели не может быть раньше её начала.')
    salary_enabled = options.get('salary_enabled') is True
    alex_enabled = options.get('alex_enabled') is True
    salary = summary['salary'] if salary_enabled else Decimal('0.00')
    alex = parse_manual(options.get('alex_amount'), 'Алекс Фреш') if alex_enabled else None
    premiums = options.get('premiums') or []
    if not isinstance(premiums, list) or len(premiums) > 50:
        raise CashReportError('Проверьте список премий (максимум 50 строк).')
    clean_premiums = []
    for i, item in enumerate(premiums, 1):
        if not isinstance(item, dict):
            raise CashReportError(f'Премия {i}: некорректная запись.')
        title = str(item.get('title') or '').strip()
        if not title or len(title) > 120:
            raise CashReportError(f'Премия {i}: укажите название (до 120 символов).')
        clean_premiums.append({'title': title, 'amount': parse_manual(item.get('amount'), f'премия {title}')})
    premiums_total = sum((item['amount'] for item in clean_premiums), Decimal('0.00'))
    balance = summary['pko'] - summary['fuel'] - salary - premiums_total - summary['cash'] - summary['transfers']
    return {
        'start': start, 'end': end, 'salary_enabled': salary_enabled,
        'salary': salary, 'alex': alex, 'premiums': clean_premiums,
        'pko': summary['pko'], 'fuel': summary['fuel'], 'cash': summary['cash'],
        'transfers': summary['transfers'], 'premium_total': premiums_total,
        'total': summary['cash'] + summary['transfers'], 'balance': balance,
    }


MONTHS = ('января', 'февраля', 'марта', 'апреля', 'мая', 'июня',
          'июля', 'августа', 'сентября', 'октября', 'ноября', 'декабря')


def week_label(start, end):
    if start.year == end.year and start.month == end.month:
        return f'Рабочая неделя {start.day} - {end.day} {MONTHS[end.month - 1]} {end.year}'
    if start.year == end.year:
        return f'Рабочая неделя {start.day} {MONTHS[start.month - 1]} - {end.day} {MONTHS[end.month - 1]} {end.year}'
    return f'Рабочая неделя {start.day} {MONTHS[start.month - 1]} {start.year} - {end.day} {MONTHS[end.month - 1]} {end.year}'


def format_money(value):
    return f'{value:,.2f}'.replace(',', '\u00a0').replace('.', ',').removesuffix(',00')


def create_docx(data, output):
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Inches(8.27), Inches(11.69)
    sec.top_margin = sec.bottom_margin = Inches(0.79)
    sec.left_margin = sec.right_margin = Inches(0.79)
    normal = doc.styles['Normal']
    normal.font.size = Pt(18)
    normal.paragraph_format.space_after = Pt(0)

    def paragraph(label, amount=None, bold_label=False, bold_amount=True):
        p = doc.add_paragraph()
        if label:
            r = p.add_run(label)
            r.bold = bold_label
        if amount is not None:
            r = p.add_run(' – ' + format_money(amount))
            r.bold = bold_amount
        return p

    paragraph(week_label(data['start'], data['end']))
    doc.add_paragraph()
    paragraph('Провёл ПКО в 1С', data['pko'])
    doc.add_paragraph()
    paragraph('Расход:', bold_label=True)
    paragraph('ГСМ', data['fuel'])
    if data['salary_enabled']:
        paragraph('ЗП', data['salary'])
    for item in data['premiums']:
        paragraph('Премия ' + item['title'], item['amount'])
    doc.add_paragraph()
    paragraph('Сдано по факту', bold_label=True)
    paragraph('На карту ИП Баранцева', data['cash'])
    paragraph('Переводы на карту Маргарите Николаевне', data['transfers'])
    paragraph('Итого: ' + format_money(data['total']), bold_label=True)
    if data['alex'] is not None:
        doc.add_paragraph()
        paragraph('Алекс Фреш', data['alex'], bold_label=True, bold_amount=True)
    doc.save(output)
