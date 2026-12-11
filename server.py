import os, sys, shutil, tempfile, threading, webbrowser, secrets, socket, time
from decimal import Decimal
from pathlib import Path
from flask import Flask, request, jsonify, send_file, after_this_request
from core import analyze as legacy_analyze, INVOICE, ValidationError, read_files, same, money

BASE=Path(getattr(sys,'_MEIPASS',Path(__file__).resolve().parent))
app=Flask(__name__,static_folder=str(BASE/'static'),static_url_path='/static')
app.config['MAX_CONTENT_LENGTH']=25*1024*1024
TOKEN=secrets.token_urlsafe(32)
state={}; lock=threading.Lock()

def check_request():
    if request.host.split(':')[0] not in ('127.0.0.1','localhost'): return False
    return secrets.compare_digest(request.headers.get('X-Local-Token',''),TOKEN)

@app.get('/')
def index():
    if request.args.get('key')!=TOKEN: return 'Нет доступа',403
    html=(BASE/'static'/'index.html').read_text('utf-8').replace('__TOKEN__',TOKEN)
    from flask import make_response
    response=make_response(html); response.headers['Cache-Control']='no-store'; response.headers['Referrer-Policy']='no-referrer'; return response

def analyze(old,new):
    from openpyxl import load_workbook
    from hashlib import sha256
    import xlrd
    wb=load_workbook(new,read_only=True,data_only=False)
    try:
        if wb.sheetnames != ['Agent_PKO']: return legacy_analyze(old,new)
        rows=iter(wb.active.values); header=next(rows,())
        if len(header)<2 or header[0]!='Agent-1.2' or header[1]!=sha256(Path(old).read_bytes()).hexdigest(): raise ValidationError('Это не тот исходный файл склада. Выберите исходник из Агента.')
        book=xlrd.open_workbook(old,formatting_info=True); ws=book.sheet_by_index(0)
        if book.nsheets!=1 or ws.ncols!=9 or str(ws.cell_value(7,7)).lower().strip()!='наш долг': raise ValidationError('Неизвестная структура склада')
        planned={}
        for tag,r,k,pko in rows:
            if tag!='H' or type(r)!=int or not 11<=r<=ws.nrows or r in planned or type(k)!=int or type(pko)!=int or not 0<=pko<=k or k<=0: raise ValidationError('Неверная строка файла переноса')
            planned[r]=(k,pko)
        client=''; out=[]
        from core import DOC,norm
        for row in range(11,ws.nrows+1):
            title=str(ws.cell_value(row-1,0)).strip(); m=INVOICE.match(title)
            if not m:
                if title and not DOC.match(title) and norm(title) not in ('итого','всего'): client=title
                continue
            cell=ws.cell(row-1,7); prev=cell.value
            if row not in planned and cell.ctype!=xlrd.XL_CELL_NUMBER: continue
            k,pk=planned.pop(row,(0,0));out.append(dict(row=row,client=client,invoice=m[1],date=m[2],old=str(prev) if prev!='' else None,amount=str(Decimal(k)/100),clear=k==0,full=bool(k and k==pk)))
        if planned: raise ValidationError('Строка переноса не является накладной; ничего не записано.')
        return out,ws.name
    finally: wb.close()

@app.post('/analyze')
def analyze_route():
    if not check_request(): return jsonify(error='Нет доступа'),403
    with lock:
        try:
            a=request.files.get('warehouse'); b=request.files.get('agent')
            if not a or not b or not a.filename.lower().endswith('.xls') or not b.filename.lower().endswith('.xlsx'):
                raise ValidationError('Выберите файл склада .xls и выгрузку агента .xlsx.')
            td=tempfile.TemporaryDirectory(prefix='perenos_'); old=Path(td.name)/'warehouse.xls'; new=Path(td.name)/'agent.xlsx'
            a.save(old); b.save(new)
            items,sheet=analyze(str(old),str(new))
            state.clear(); state.update(td=td,old=str(old),new=str(new),items=items,sheet=sheet,warehouse_name=a.filename)
            groups={}
            for x in items:
                g=groups.setdefault(x['client'],{'client':x['client'],'count':0,'total':Decimal('0')});g['count']+=1;g['total']+=Decimal(x['amount'])
            return jsonify(items=items,groups=[dict(client=g['client'],count=g['count'],total=str(g['total'])) for g in groups.values()],total=str(sum((Decimal(x['amount']) for x in items),Decimal('0'))))
        except ValidationError as e: state.clear(); return jsonify(error=str(e)),400
        except Exception as e: state.clear(); return jsonify(error='Ошибка анализа: '+str(e)),500

def write_excel(src,out,items,sheet,mode):
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize(); excel=None; wb=None
    try:
        shutil.copy2(src,out)
        excel=win32com.client.DispatchEx('Excel.Application')
        excel.Visible=False; excel.DisplayAlerts=False; excel.AskToUpdateLinks=False
        excel.AutomationSecurity=3
        wb=excel.Workbooks.Open(str(out),UpdateLinks=0,ReadOnly=False,IgnoreReadOnlyRecommended=True,AddToMru=False)
        excel.Calculation=-4135
        ws=wb.Worksheets(sheet)
        for e in items:
            c=ws.Cells(e['row'],8)
            if c.HasFormula or c.MergeCells: raise ValidationError(f"H{e['row']}: ячейка содержит формулу или объединена; изменение запрещено.")
            if e.get('clear'): c.ClearContents()
            else: c.Value=float(Decimal(e['amount']))
            if mode!='none':
                if not e.get('clear') and (mode=='all' or e.get('full')): c.Interior.Color=0x50B000
                else: c.Interior.ColorIndex=-4142
        wb.Save(); wb.Close(SaveChanges=False); wb=None
    finally:
        if wb is not None:
            try: wb.Close(SaveChanges=False)
            except Exception: pass
        if excel is not None:
            try: excel.Quit()
            except Exception: pass
        pythoncom.CoUninitialize()

def verify(old_path,out,items):
    import xlrd
    a=xlrd.open_workbook(old_path,formatting_info=True); b=xlrd.open_workbook(out,formatting_info=True)
    if a.nsheets!=b.nsheets: raise ValidationError('Проверка результата: изменилось число листов.')
    planned={x['row']:(None if x.get('clear') else Decimal(x['amount'])) for x in items}
    for sa,sb in zip(a.sheets(),b.sheets()):
        if sa.name!=sb.name or sa.nrows!=sb.nrows or sa.ncols!=sb.ncols or sorted(sa.merged_cells)!=sorted(sb.merged_cells): raise ValidationError('Проверка результата: изменилась структура листа.')
        for r in range(sa.nrows):
            for c in range(sa.ncols):
                before=sa.cell_value(r,c); after=sb.cell_value(r,c)
                if c==7 and r+1 in planned:
                    if money(after,f'H{r+1} результата')!=planned[r+1]: raise ValidationError(f'Проверка результата: неверная сумма H{r+1}.')
                elif not same(before,after): raise ValidationError(f'Проверка результата: неожиданное изменение в строке {r+1}, колонке {c+1}.')

@app.post('/export')
def export_route():
    if not check_request(): return jsonify(error='Нет доступа'),403
    with lock:
        try:
            if not state or not state.get('items'): raise ValidationError('Нет сумм для переноса. Сначала выберите и проверьте файлы.')
            items,sheet=analyze(state['old'],state['new'])
            if items!=state['items'] or sheet!=state['sheet']: raise ValidationError('Данные изменились после проверки. Выполните анализ заново.')
            target=Path(state['td'].name)/'result.xls'
            try:
                mode=request.args.get('green','none');write_excel(state['old'],target,items,sheet,mode); verify(state['old'],str(target),items)
            except Exception:
                target.unlink(missing_ok=True); raise
            name=Path(state['warehouse_name']).stem+'_суммы.xls'
            return send_file(target,as_attachment=True,download_name=name,mimetype='application/vnd.ms-excel',max_age=0)
        except ValidationError as e: return jsonify(error=str(e)),400
        except Exception as e: return jsonify(error='Не удалось сохранить через Excel. Убедитесь, что Microsoft Excel установлен и активирован. Подробности: '+str(e)),500


from cash_report import CashReportError, read_summary, build_data, create_docx, format_money, week_label
cash_state = {}

@app.post('/cash/analyze')
def cash_analyze_route():
    if not check_request(): return jsonify(error='Нет доступа'),403
    with lock:
        td = None
        try:
            upload = request.files.get('report')
            if not upload or not upload.filename.lower().endswith('.xlsx'):
                raise CashReportError('Выберите Excel-отчёт кассы в формате .xlsx.')
            td = tempfile.TemporaryDirectory(prefix='cash_report_')
            path = Path(td.name) / 'cash.xlsx'
            upload.save(path)
            summary = read_summary(path)
            if cash_state.get('td'): cash_state['td'].cleanup()
            cash_state.clear(); cash_state.update(td=td, path=str(path), summary=summary)
            return jsonify(summary={key: str(value) for key, value in summary.items()})
        except CashReportError as exc:
            if td: td.cleanup()
            cash_state.clear()
            return jsonify(error=str(exc)),400
        except Exception as exc:
            if td: td.cleanup()
            cash_state.clear()
            return jsonify(error='Ошибка чтения отчёта кассы: '+str(exc)),500


def cash_document_data(options):
    if not cash_state.get('summary'):
        raise CashReportError('Сначала загрузите и проверьте отчёт кассы.')
    data = build_data(cash_state['summary'], options)
    lines = [week_label(data['start'], data['end']), '',
             'Провёл ПКО в 1С – '+format_money(data['pko']), '', 'Расход:',
             'ГСМ – '+format_money(data['fuel'])]
    if data['salary_enabled']: lines.append('ЗП – '+format_money(data['salary']))
    for item in data['premiums']: lines.append('Премия '+item['title']+' – '+format_money(item['amount']))
    lines.extend(['', 'Сдано по факту', 'На карту ИП Баранцева – '+format_money(data['cash']),
                  'Переводы на карту Маргарите Николаевне – '+format_money(data['transfers']),
                  'Итого: '+format_money(data['total'])])
    if data['alex'] is not None: lines.extend(['', 'Алекс Фреш – '+format_money(data['alex'])])
    data['document']='\n'.join(lines)
    return data

@app.post('/cash/preview')
def cash_preview_route():
    if not check_request(): return jsonify(error='Нет доступа'),403
    try:
        data = cash_document_data(request.get_json(silent=True) or {})
        response = {key: str(data[key]) for key in ('pko','fuel','cash','transfers','salary','premium_total','total','balance')}
        response.update(salary_enabled=data['salary_enabled'], alex=None if data['alex'] is None else str(data['alex']), document=data['document'])
        return jsonify(response)
    except CashReportError as exc: return jsonify(error=str(exc)),400

@app.post('/cash/docx')
def cash_docx_route():
    if not check_request(): return jsonify(error='Нет доступа'),403
    try:
        data=cash_document_data(request.get_json(silent=True) or {})
        output=Path(cash_state['td'].name)/'Итоги_кассы.docx'
        create_docx(data,output)
        return send_file(output,as_attachment=True,download_name='Итоги_кассы.docx',mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document',max_age=0)
    except CashReportError as exc: return jsonify(error=str(exc)),400
    except Exception as exc: return jsonify(error='Не удалось создать Word: '+str(exc)),500

if __name__=='__main__':
    from werkzeug.serving import make_server
    try:
        server=make_server('127.0.0.1',0,app,threaded=False)
        url=f'http://127.0.0.1:{server.server_port}/?key={TOKEN}'
        print('Перенос сумм запущен. Не закрывайте это окно до завершения работы.')
        print('Если страница не открылась, скопируйте адрес в браузер:',url)
        print('Для выхода нажмите Ctrl+C или закройте это окно.')
        threading.Timer(1,lambda:webbrowser.open(url)).start(); server.serve_forever()
    except Exception as e:
        print('Ошибка запуска:',e); input('Нажмите Enter для выхода...')
