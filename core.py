import re, unicodedata
from decimal import Decimal, InvalidOperation
from collections import defaultdict
import xlrd
from openpyxl import load_workbook

class ValidationError(Exception): pass

def norm(s):
    return re.sub(r'\s+', ' ', unicodedata.normalize('NFKC', str(s or '')).strip()).casefold()

def money(v, where):
    if v is None or v == '': return None
    if isinstance(v, bool) or isinstance(v,str): raise ValidationError(f'{where}: сумма должна быть числом, не текстом или формулой.')
    try:
        d=Decimal(str(v))
        if not d.is_finite() or d < 0 or d != d.quantize(Decimal('0.01')): raise ValueError()
        return d.quantize(Decimal('0.01'))
    except (InvalidOperation, ValueError): raise ValidationError(f'{where}: некорректная сумма (допустимы неотрицательные числа с точностью до копеек).')

def same(a,b):
    if a in (None,'') and b in (None,''): return True
    if isinstance(a,(int,float)) and not isinstance(a,bool) and isinstance(b,(int,float)) and not isinstance(b,bool):
        return abs(Decimal(str(a))-Decimal(str(b))) < Decimal('0.00000001')
    return a==b

def read_files(old_path, new_path):
    try:
        book=xlrd.open_workbook(old_path, formatting_info=True)
        if book.nsheets != 1: raise ValidationError('В файле склада должен быть один лист.')
        sheet=book.sheet_by_index(0)
        original=[[sheet.cell_value(r,c) for c in range(sheet.ncols)] for r in range(sheet.nrows)]
        wb=load_workbook(new_path,read_only=True,data_only=False, keep_links=False)
        try:
            if len(wb.worksheets)!=1: raise ValidationError('В выгрузке агента должен быть один лист.')
            ws=wb.worksheets[0]
            if ws.max_row != sheet.nrows or ws.max_column != sheet.ncols: raise ValidationError('Файлы различаются по размеру таблицы. Выберите складской файл, загруженный в агент перед выгрузкой.')
            source=[list(r) for r in ws.iter_rows(min_row=1,max_row=sheet.nrows,min_col=1,max_col=sheet.ncols,values_only=True)]
        finally: wb.close()
        return original,source,sheet.name
    except ValidationError: raise
    except Exception as e: raise ValidationError('Не удалось прочитать файлы. Убедитесь, что выбран исходный .xls и выгрузка .xlsx: '+str(e))

INVOICE = re.compile(r'^Реализация товаров и услуг\s+([^\s]+)\s+от\s+(\d{2}\.\d{2}\.\d{4})(?:\s+\d{1,2}:\d{2}:\d{2})?\s*$',re.I)
DOC = re.compile(r'^(?:Реализация товаров и услуг|Поступление безналичных ДС)\s+',re.I)

def analyze(old_path, new_path):
    old,src,sheet=read_files(old_path,new_path)
    if len(old)<11 or len(old[0]) != 9 or norm(old[7][7]) != 'наш долг': raise ValidationError('Не найдена ожидаемая таблица 1С: требуется колонка H «Наш долг».')
    # A stricter invariant prevents accidentally combining different weekly statements.
    for r,(a,b) in enumerate(zip(old,src),1):
        for c,(x,y) in enumerate(zip(a,b),1):
            if c!=8 and not same(x,y): raise ValidationError(f'Файлы не совпадают в строке {r}, колонке {c}. Выберите именно тот файл склада, который был загружен в «Торговый агент».')
    entries=[]; seen=defaultdict(list); client=None
    for i,(a,b) in enumerate(zip(old,src),1):
        if i<=10: continue
        text=str(a[0] or '').strip(); m=INVOICE.match(text)
        if not m:
            if text and not DOC.match(text) and norm(text) not in ('итого','всего'):
                client=text
            if not same(a[7],b[7]): raise ValidationError(f'Строка {i}: обнаружено изменение «Наш долг» вне строки накладной. Перенос остановлен.')
            continue
        if not client: raise ValidationError(f'Строка {i}: не определён клиент накладной.')
        key=(norm(client),norm(m.group(1)),m.group(2))
        seen[key].append(i)
        if same(a[7],b[7]): continue
        if b[7] is None or b[7]=='': continue
        value=money(b[7],f'H{i} выгрузки')
        if value == 0: raise ValidationError(f'H{i}: указана нулевая сумма. Проверьте её вручную; нули не переносятся.')
        prior=money(a[7],f'H{i} файла склада')
        entries.append(dict(row=i,client=client,invoice=m.group(1),date=m.group(2),amount=str(value),old=None if prior is None else str(prior),key=key))
    for e in entries:
        if len(seen[e['key']]) != 1: raise ValidationError(f"Повтор накладной {e['invoice']} клиента {e['client']} в строках {seen[e['key']]}. Перенос остановлен.")
    return entries, sheet
