from fastapi import FastAPI, Request, Form, UploadFile, File, Response
from fastapi.responses import HTMLResponse, RedirectResponse, StreamingResponse, FileResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
import pandas as pd
from io import BytesIO
import re
import shutil
from datetime import datetime
from typing import List
from urllib.parse import quote, unquote, parse_qsl, urlencode
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter

from db import init_db, get_conn, DB_PATH, BACKUP_DIR, hash_password, new_uid
from labels import make_label_pdf

app = FastAPI(title="China Packing CRM v13")
app.mount("/static", StaticFiles(directory="static"), name="static")
templates = Jinja2Templates(directory="templates")
init_db()


LANGS = {'ru', 'zh'}

def pick_lang(request: Request, lang: str = ''):
    if lang in LANGS:
        return lang
    cookie_lang = request.cookies.get('crm_lang', '')
    return cookie_lang if cookie_lang in LANGS else 'ru'

def next_url(request: Request):
    # сохраняем текущую страницу и процесс сборки: /scan?uid=...
    # lang убираем, чтобы переключатель не возвращал старый язык.
    pairs = [(k, v) for k, v in parse_qsl(request.url.query, keep_blank_values=True) if k != 'lang']
    q = urlencode(pairs)
    rel = request.url.path + (("?" + q) if q else "")
    # Важно: оставляем / ? = безопасными, & кодируем, иначе next превращался в %2Fscan
    # и set_lang сбрасывал процесс на главную.
    return quote(rel, safe='/?=')

@app.middleware('http')
async def lang_cookie_middleware(request: Request, call_next):
    response = await call_next(request)
    lang = request.query_params.get('lang')
    if lang in LANGS:
        response.set_cookie('crm_lang', lang, max_age=60*60*24*365)
    return response


def tr(lang, ru, zh): return zh if lang == "zh" else ru

def warehouse_short(code: str):
    # "2-T TUL" -> "TUL", fallback -> cleaned code
    parts = (code or "").strip().split()
    return (parts[-1] if parts else "WH").replace('-', '').upper()

def make_bag_code(warehouse: str, n: int):
    # Уникальный внутренний код для базы. На этикетке крупно показываем только No 0001.
    return f"{warehouse_short(warehouse)}-{n:04d}"

def parse_bag_uid(raw: str):
    raw = (raw or '').strip()
    if not raw:
        return ''
    # Новый QR v8: BAGUID|F3A91C2D4E01
    parts = re.split(r"[|;\s]+", raw)
    for i, p in enumerate(parts):
        if p.upper() == 'BAGUID' and i + 1 < len(parts):
            return re.sub(r'[^A-Z0-9]', '', parts[i+1].upper())
    m = re.search(r"BAGUID[^A-Z0-9]*([A-Z0-9]{8,32})", raw, flags=re.I)
    if m:
        return m.group(1).upper()
    # Старые этикетки можно открыть только если QR содержит уже уникальный код склада: TUL-0001, KOL-0001
    m = re.search(r"\b([A-Z]{2,5}-\d{4,8})\b", raw, flags=re.I)
    if m:
        code = m.group(1).upper()
        conn = get_conn(); row = conn.execute("SELECT uid FROM bags WHERE bag_code=?", (code,)).fetchone(); conn.close()
        return row['uid'] if row else ''
    return ''

def current_user(request: Request):
    u = request.cookies.get('crm_user', '')
    if not u: return None
    conn = get_conn(); row = conn.execute("SELECT * FROM users WHERE username=?", (u,)).fetchone(); conn.close()
    return row

def ctx(request, lang='', **kwargs):
    lang = pick_lang(request, lang)
    d = {'request': request, 'lang': lang, 'tr': tr, 'user': current_user(request), 'next_url': next_url(request)}; d.update(kwargs); return d

def require_user(request: Request): return current_user(request) is not None

def redirect_login(): return RedirectResponse('/login', status_code=303)

@app.get('/set_lang')
def set_lang(lang: str = 'ru', next: str = '/'):
    if lang not in LANGS:
        lang = 'ru'
    next = unquote(next or '/')
    if not next.startswith('/') or next.startswith('//'):
        next = '/'
    r = RedirectResponse(next, status_code=303)
    r.set_cookie('crm_lang', lang, max_age=60*60*24*365)
    return r

@app.get('/login', response_class=HTMLResponse)
def login_page(request: Request, lang: str = '', error: str = ''):
    return templates.TemplateResponse('login.html', ctx(request, lang, error=error))

@app.post('/login')
def login(response: Response, username: str = Form(...), password: str = Form(...)):
    conn = get_conn(); u = conn.execute("SELECT * FROM users WHERE username=? AND password_hash=?", (username.strip(), hash_password(password))).fetchone(); conn.close()
    if not u: return RedirectResponse('/login?error=1', status_code=303)
    r = RedirectResponse('/', status_code=303); r.set_cookie('crm_user', username.strip(), max_age=60*60*24*30); return r

@app.get('/logout')
def logout():
    r = RedirectResponse('/login', status_code=303); r.delete_cookie('crm_user'); return r

@app.get('/', response_class=HTMLResponse)
def home(request: Request, lang: str = ''):
    if not require_user(request): return redirect_login()
    conn = get_conn()
    stats = {
        'products': conn.execute("SELECT COUNT(*) c FROM products").fetchone()['c'],
        'bags': conn.execute("SELECT COUNT(*) c FROM bags").fetchone()['c'],
        'closed': conn.execute("SELECT COUNT(*) c FROM bags WHERE status='closed'").fetchone()['c'],
        'items': conn.execute("SELECT COALESCE(SUM(qty),0) c FROM bag_items").fetchone()['c'],
    }
    wh = conn.execute("SELECT b.warehouse, COUNT(DISTINCT b.id) bags, COALESCE(SUM(i.qty),0) qty FROM bags b LEFT JOIN bag_items i ON b.id=i.bag_id GROUP BY b.warehouse ORDER BY b.warehouse").fetchall()
    conn.close(); return templates.TemplateResponse('index.html', ctx(request, lang, stats=stats, wh=wh))

@app.get('/products', response_class=HTMLResponse)
def products(request: Request, lang: str = ''):
    if not require_user(request): return redirect_login()
    conn = get_conn(); rows = conn.execute("SELECT * FROM products ORDER BY article, size LIMIT 500").fetchall(); conn.close()
    return templates.TemplateResponse('products.html', ctx(request, lang, rows=rows))


def normalize_product_import_df(df):
    aliases = {
        'barcode': ['barcode', 'bar code', 'штрихкод', 'шк', 'баркод', '条码'],
        'article': ['article', 'артикул', 'арт', '货号'],
        'factory_code': ['factory_code', 'factory code', 'код фабрики', 'код товара фабрики', '工厂货号'],
        'size': ['size', 'размер', '尺码'],
        'color': ['color', 'цвет', '颜色'],
        'model': ['model', 'модель', '款号'],
        'name_ru': ['name_ru', 'название ru', 'название', '名称ru'],
        'name_zh': ['name_zh', '中文名称', 'название zh', '名称'],
        'legal_entity': ['legal_entity', 'юр.лицо', 'юр лицо', 'юрлицо', '公司'],
        'price_yuan': ['price_yuan', 'цена в юанях', 'цена юань', '¥', '价格', '人民币价格'],
    }
    lower_map = {str(c).strip().lower(): c for c in df.columns}
    out = pd.DataFrame()
    for target, names in aliases.items():
        source = None
        for name in names:
            if name.lower() in lower_map:
                source = lower_map[name.lower()]
                break
        out[target] = df[source] if source is not None else ''
    return out

@app.get('/products/template')
def products_template(request: Request):
    if not require_user(request): return redirect_login()
    output = BytesIO()
    wb = Workbook()
    ws = wb.active
    ws.title = 'Товары'
    headers = ['barcode', 'article', 'factory_code', 'size', 'color', 'model', 'name_ru', 'name_zh', 'legal_entity', 'price_yuan']
    ws.append(headers)
    ws.append(['460000000001', '081510', 'D15', 'S, 46', 'black', 'A18016', 'Поло мужское', '男士Polo衫', 'Интрейд', 37])
    ws.append(['460000000002', '081511', 'D15', 'S, 47', 'black', 'A18016', 'Поло мужское', '男士Polo衫', 'Интрейд', 37])
    fill = PatternFill('solid', fgColor='FFF200')
    border = Border(left=Side(style='thin', color='999999'), right=Side(style='thin', color='999999'), top=Side(style='thin', color='999999'), bottom=Side(style='thin', color='999999'))
    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = fill
        cell.border = border
        cell.alignment = Alignment(horizontal='center')
    widths = [18, 14, 18, 12, 14, 14, 22, 22, 16, 14]
    for idx, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    wb.save(output); output.seek(0)
    return StreamingResponse(output, media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', headers={'Content-Disposition': 'attachment; filename=products_template.xlsx'})

@app.post('/products/add')
def product_add(request: Request, barcode: str = Form(...), article: str = Form(''), factory_code: str = Form(''), size: str = Form(''), color: str = Form(''), model: str = Form(''), name_ru: str = Form(''), name_zh: str = Form(''), legal_entity: str = Form(''), price_yuan: str = Form('')):
    if not require_user(request): return redirect_login()
    price = float(price_yuan) if str(price_yuan).strip() else None
    conn = get_conn(); conn.execute("""INSERT OR REPLACE INTO products(barcode, article, factory_code, size, color, model, name_ru, name_zh, legal_entity, price_yuan) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""", (barcode.strip(), article, factory_code, size, color, model, name_ru, name_zh, legal_entity, price)); conn.commit(); conn.close()
    return RedirectResponse('/products', status_code=303)

@app.post('/products/import')
async def products_import(request: Request, file: UploadFile = File(...)):
    if not require_user(request): return redirect_login()
    content = await file.read(); raw_df = pd.read_csv(BytesIO(content)) if file.filename.lower().endswith('.csv') else pd.read_excel(BytesIO(content))
    required = ['barcode', 'article', 'factory_code', 'size', 'color', 'model', 'name_ru', 'name_zh', 'legal_entity', 'price_yuan']
    df = normalize_product_import_df(raw_df)
    conn = get_conn()
    for _, r in df[required].fillna('').iterrows():
        vals = [str(r[c]).strip() for c in required]
        if vals[0]:
            price = float(vals[9].replace(' ', '').replace('\xa0', '').replace(',', '.')) if vals[9] else None
            conn.execute("""INSERT OR REPLACE INTO products(barcode, article, factory_code, size, color, model, name_ru, name_zh, legal_entity, price_yuan) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""", (*vals[:9], price))
    conn.commit(); conn.close(); return RedirectResponse('/products', status_code=303)

@app.get('/bags', response_class=HTMLResponse)
def bags(request: Request, lang: str = ''):
    if not require_user(request): return redirect_login()
    conn = get_conn(); warehouses = conn.execute("SELECT * FROM warehouses WHERE active=1 ORDER BY code").fetchall(); conn.close()
    return templates.TemplateResponse('bags.html', ctx(request, lang, warehouses=warehouses))

@app.post('/bags/generate')
def bags_generate(request: Request, start: int = Form(...), count: int = Form(...), warehouse: str = Form(...)):
    if not require_user(request): return redirect_login()
    user = current_user(request); conn = get_conn(); bags = []
    for n in range(start, start + count):
        uid = new_uid()
        bag_code = make_bag_code(warehouse, n)
        # если такой номер на складе уже есть, не перезаписываем, создаем новый uid только для новых
        existing = conn.execute("SELECT * FROM bags WHERE bag_code=?", (bag_code,)).fetchone()
        if existing:
            bags.append(dict(existing))
        else:
            conn.execute("INSERT INTO bags(uid, bag_code, bag_number, warehouse, operator) VALUES (?, ?, ?, ?, ?)", (uid, bag_code, n, warehouse, user['username']))
            bags.append({'uid': uid, 'bag_code': bag_code, 'bag_number': n, 'warehouse': warehouse})
    conn.commit(); conn.close(); pdf = make_label_pdf(bags)
    return StreamingResponse(BytesIO(pdf), media_type='application/pdf', headers={'Content-Disposition':'attachment; filename=bag_labels.pdf'})

@app.get('/scan', response_class=HTMLResponse)
def scan_page(request: Request, uid: str = '', error: str = '', code: str = '', lang: str = ''):
    if not require_user(request): return redirect_login()
    conn = get_conn(); bag_row = conn.execute("SELECT * FROM bags WHERE uid=?", (uid,)).fetchone() if uid else None
    items = conn.execute("SELECT * FROM bag_items WHERE bag_id=? ORDER BY id DESC", (bag_row['id'],)).fetchall() if bag_row else []
    conn.close(); return templates.TemplateResponse('scan.html', ctx(request, lang, bag=bag_row, items=items, error=error, code=code))

@app.post('/scan/bag')
def scan_bag(request: Request, bag_code: str = Form(...)):
    if not require_user(request): return redirect_login()
    uid = parse_bag_uid(bag_code)
    if not uid: return RedirectResponse('/scan?error=not_bag', status_code=303)
    conn = get_conn(); bag = conn.execute("SELECT * FROM bags WHERE uid=?", (uid,)).fetchone(); conn.close()
    if not bag: return RedirectResponse('/scan?error=bag_not_found', status_code=303)
    return RedirectResponse(f'/scan?uid={uid}', status_code=303)

@app.post('/scan/item')
def scan_item(request: Request, uid: str = Form(...), barcode: str = Form(...)):
    if not require_user(request): return redirect_login()
    uid = uid.strip(); barcode = barcode.strip()
    if parse_bag_uid(barcode):
        return RedirectResponse(f'/scan?uid={uid}&error=scanned_bag_in_item', status_code=303)

    conn = get_conn()
    bag = conn.execute("SELECT * FROM bags WHERE uid=?", (uid,)).fetchone()
    product = conn.execute("SELECT * FROM products WHERE barcode=?", (barcode,)).fetchone()

    if not bag:
        conn.close()
        return RedirectResponse('/scan?error=bag_not_found', status_code=303)

    if not product:
        conn.close()
        # ВАЖНО: неизвестный ШК НЕ добавляем в мешок. Сразу ошибка + громкий звук на странице.
        return RedirectResponse(f'/scan?uid={uid}&error=unknown_barcode&code={quote(barcode)}', status_code=303)

    conn.execute("""
        INSERT INTO bag_items(bag_id, product_id, barcode, article, factory_code, size, qty)
        VALUES (?, ?, ?, ?, ?, ?, 1)
        ON CONFLICT(bag_id, barcode) DO UPDATE SET qty = qty + 1
    """, (bag['id'], product['id'], barcode, product['article'], product['factory_code'], product['size']))
    conn.execute("UPDATE bags SET operator=? WHERE id=?", (current_user(request)['username'], bag['id']))
    conn.commit(); conn.close()
    return RedirectResponse(f'/scan?uid={uid}', status_code=303)

@app.post('/scan/update_qty')
def update_qty(request: Request, uid: str = Form(...), item_id: int = Form(...), qty: int = Form(...)):
    if not require_user(request): return redirect_login()
    conn = get_conn(); conn.execute("UPDATE bag_items SET qty=? WHERE id=?", (qty, item_id)); conn.commit(); conn.close(); return RedirectResponse(f'/scan?uid={uid}', status_code=303)

@app.post('/scan/undo')
def undo(request: Request, uid: str = Form(...)):
    if not require_user(request): return redirect_login()
    conn = get_conn(); bag = conn.execute("SELECT * FROM bags WHERE uid=?", (uid,)).fetchone()
    if bag:
        last = conn.execute("SELECT * FROM bag_items WHERE bag_id=? ORDER BY id DESC LIMIT 1", (bag['id'],)).fetchone()
        if last: conn.execute("UPDATE bag_items SET qty=qty-1 WHERE id=?", (last['id'],)) if last['qty'] > 1 else conn.execute("DELETE FROM bag_items WHERE id=?", (last['id'],)); conn.commit()
    conn.close(); return RedirectResponse(f'/scan?uid={uid}', status_code=303)

@app.post('/scan/clear')
def clear(request: Request, uid: str = Form(...)):
    if not require_user(request): return redirect_login()
    conn = get_conn(); bag = conn.execute("SELECT * FROM bags WHERE uid=?", (uid,)).fetchone()
    if bag: conn.execute("DELETE FROM bag_items WHERE bag_id=?", (bag['id'],)); conn.commit()
    conn.close(); return RedirectResponse(f'/scan?uid={uid}', status_code=303)

@app.post('/scan/close')
def close_bag(request: Request, uid: str = Form(...)):
    if not require_user(request): return redirect_login()
    conn = get_conn(); conn.execute("UPDATE bags SET status='closed', operator=?, closed_at=CURRENT_TIMESTAMP WHERE uid=?", (current_user(request)['username'], uid)); conn.commit(); conn.close(); return RedirectResponse('/reports', status_code=303)

@app.get('/reports', response_class=HTMLResponse)
def reports(request: Request, warehouse: str = '', status: str = '', lang: str = ''):
    if not require_user(request): return redirect_login()
    conn = get_conn(); warehouses = conn.execute("SELECT * FROM warehouses WHERE active=1 ORDER BY code").fetchall()
    where=[]; params=[]
    if warehouse: where.append('b.warehouse=?'); params.append(warehouse)
    if status: where.append('b.status=?'); params.append(status)
    where_sql = ('WHERE ' + ' AND '.join(where)) if where else ''
    bags = conn.execute(f"""SELECT b.*, COALESCE(SUM(i.qty),0) total_qty FROM bags b LEFT JOIN bag_items i ON b.id=i.bag_id {where_sql} GROUP BY b.id ORDER BY b.warehouse, b.bag_number""", params).fetchall(); conn.close()
    return templates.TemplateResponse('reports.html', ctx(request, lang, bags=bags, warehouses=warehouses, current_warehouse=warehouse, current_status=status))

@app.get('/reports/{uid}', response_class=HTMLResponse)
def report_detail(request: Request, uid: str, lang: str = ''):
    if not require_user(request): return redirect_login()
    conn = get_conn(); bag = conn.execute("SELECT * FROM bags WHERE uid=?", (uid,)).fetchone(); items = conn.execute("SELECT * FROM bag_items WHERE bag_id=? ORDER BY article, size", (bag['id'],)).fetchall() if bag else []; conn.close()
    return templates.TemplateResponse('report_detail.html', ctx(request, lang, bag=bag, items=items))

def build_packing_xlsx(rows):
    output = BytesIO()
    wb = Workbook()
    ws = wb.active
    ws.title = 'Упаковочные листы'

    headers = ['Город', '№ мешка', 'Артикул', 'Размер', 'Кол-во', 'Юр.лицо', 'Цена в юанях']
    ws.append(headers)

    thin = Side(style='thin', color='D9D9D9')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill('solid', fgColor='FFFFFF')
    qty_header_fill = PatternFill('solid', fgColor='FFFF00')
    subtotal_fill = PatternFill('solid', fgColor='FFFF66')
    total_fill = PatternFill('solid', fgColor='74F542')
    center = Alignment(horizontal='center', vertical='center', wrap_text=True)
    left = Alignment(horizontal='left', vertical='center')

    for cell in ws[1]:
        cell.font = Font(bold=True)
        cell.fill = qty_header_fill if cell.column == 5 else header_fill
        cell.border = border
        cell.alignment = center
    ws.freeze_panes = 'A2'

    if rows:
        # ожидаемый порядок: склад -> номер мешка -> артикул -> размер
        current_wh = None
        wh_start_row = None
        wh_bag_count = 0
        wh_total_qty = 0
        current_bag_uid = None
        bag_start_row = None
        bag_total_qty = 0
        bag_number = None

        def close_bag(end_row):
            nonlocal bag_start_row, bag_total_qty, bag_number
            if bag_start_row is None:
                return
            if end_row - bag_start_row > 1:
                ws.merge_cells(start_row=bag_start_row, start_column=2, end_row=end_row - 1, end_column=2)
            # строка итога по мешку
            ws.append(['', '', '', '', bag_total_qty, '', ''])
            sr = ws.max_row
            ws.cell(sr, 5).fill = subtotal_fill
            ws.cell(sr, 5).font = Font(bold=False)
            ws.cell(sr, 5).number_format = '# ##0'
            for col in range(1, 8):
                ws.cell(sr, col).border = border
                ws.cell(sr, col).alignment = center
            bag_start_row = None
            bag_total_qty = 0
            bag_number = None

        def close_warehouse(end_row):
            nonlocal wh_start_row, wh_bag_count, wh_total_qty
            if wh_start_row is None:
                return
            # объединяем город от первой строки склада до строки перед зеленым итогом
            merge_end = ws.max_row
            if merge_end >= wh_start_row:
                ws.merge_cells(start_row=wh_start_row, start_column=1, end_row=merge_end, end_column=1)
                ws.cell(wh_start_row, 1).alignment = center
                ws.cell(wh_start_row, 1).font = Font(size=16)
            ws.append(['', wh_bag_count, '', '', wh_total_qty, '', ''])
            tr = ws.max_row
            ws.cell(tr, 2).fill = total_fill
            ws.cell(tr, 5).fill = total_fill
            ws.cell(tr, 2).number_format = '# ##0'
            ws.cell(tr, 5).number_format = '# ##0'
            for col in range(1, 8):
                ws.cell(tr, col).border = border
                ws.cell(tr, col).alignment = center
            wh_start_row = None
            wh_bag_count = 0
            wh_total_qty = 0

        for r in rows:
            wh = r['warehouse'] or ''
            uid = r['uid']
            if current_wh is not None and wh != current_wh:
                close_bag(ws.max_row + 1)
                close_warehouse(ws.max_row + 1)
                current_bag_uid = None
            if current_wh != wh:
                current_wh = wh
                wh_start_row = ws.max_row + 1

            if current_bag_uid is not None and uid != current_bag_uid:
                close_bag(ws.max_row + 1)
            if current_bag_uid != uid:
                current_bag_uid = uid
                bag_start_row = ws.max_row + 1
                bag_number = r['bag_number']
                wh_bag_count += 1

            qty = r['qty'] or 0
            wh_total_qty += qty
            bag_total_qty += qty
            price = r['price_yuan'] if r['price_yuan'] is not None else ''
            ws.append([wh, bag_number, r['article'], r['size'], qty, r['legal_entity'] or '', price])

        close_bag(ws.max_row + 1)
        close_warehouse(ws.max_row + 1)

    widths = [15, 13, 16, 14, 12, 16, 14]
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    for row in ws.iter_rows():
        for cell in row:
            cell.border = border
            cell.alignment = center if cell.column in [1, 2, 4, 5, 7] else left
            if cell.column in [5]:
                cell.number_format = '# ##0'
            if cell.column == 7:
                cell.number_format = '0.##'
    ws.row_dimensions[1].height = 22
    wb.save(output)
    output.seek(0)
    return output.getvalue()


@app.post('/reports/delete')
def reports_delete(request: Request, bag_uid: List[str] = Form([]), warehouse: str = Form(''), status: str = Form('')):
    if not require_user(request): return redirect_login()
    if bag_uid:
        conn = get_conn()
        placeholders = ','.join(['?'] * len(bag_uid))
        bag_ids = [r['id'] for r in conn.execute(f"SELECT id FROM bags WHERE uid IN ({placeholders})", bag_uid).fetchall()]
        if bag_ids:
            id_placeholders = ','.join(['?'] * len(bag_ids))
            conn.execute(f"DELETE FROM bag_items WHERE bag_id IN ({id_placeholders})", bag_ids)
            conn.execute(f"DELETE FROM bags WHERE id IN ({id_placeholders})", bag_ids)
            conn.commit()
        conn.close()
    qs = []
    if warehouse: qs.append('warehouse=' + quote(warehouse))
    if status: qs.append('status=' + quote(status))
    return RedirectResponse('/reports' + (('?' + '&'.join(qs)) if qs else ''), status_code=303)

@app.post('/reports/export')
def reports_export(request: Request, bag_uid: List[str] = Form([]), warehouse: str = Form(''), status: str = Form('')):
    if not require_user(request): return redirect_login()
    conn = get_conn(); params=[]; where=[]
    if bag_uid:
        where.append('b.uid IN (%s)' % ','.join(['?'] * len(bag_uid))); params += bag_uid
    else:
        if warehouse: where.append('b.warehouse=?'); params.append(warehouse)
        if status: where.append('b.status=?'); params.append(status)
    where_sql = ('WHERE ' + ' AND '.join(where)) if where else ''
    rows = conn.execute(f"""
        SELECT b.uid, b.bag_code, b.bag_number, b.warehouse,
               COALESCE(NULLIF(i.article,''),'UNKNOWN') article, COALESCE(NULLIF(i.size,''),'') size,
               SUM(i.qty) qty, COALESCE(p.legal_entity,'') legal_entity, p.price_yuan
        FROM bags b
        JOIN bag_items i ON b.id=i.bag_id
        LEFT JOIN products p ON i.product_id=p.id
        {where_sql}
        GROUP BY b.uid, i.article, i.size, p.legal_entity, p.price_yuan
        ORDER BY b.warehouse, b.bag_number, i.article, i.size
    """, params).fetchall(); conn.close()
    xlsx = build_packing_xlsx(rows)
    filename = f"packing_lists_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return StreamingResponse(BytesIO(xlsx), media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', headers={'Content-Disposition': f'attachment; filename={filename}'})

@app.get('/search', response_class=HTMLResponse)
def search_page(request: Request, q: str = '', lang: str = ''):
    if not require_user(request): return redirect_login()
    rows=[]
    if q:
        like=f"%{q.strip()}%"; conn=get_conn(); rows=conn.execute("""
        SELECT p.barcode product_barcode, COALESCE(p.article,i.article) article, COALESCE(p.factory_code,i.factory_code) factory_code, COALESCE(p.size,i.size) size,
               b.uid, b.bag_code, b.warehouse, b.status, i.qty, b.closed_at
        FROM bag_items i JOIN bags b ON i.bag_id=b.id LEFT JOIN products p ON i.product_id=p.id
        WHERE i.barcode LIKE ? OR p.article LIKE ? OR p.factory_code LIKE ? OR i.article LIKE ? OR i.factory_code LIKE ?
        ORDER BY b.id DESC""", (like,like,like,like,like)).fetchall(); conn.close()
    return templates.TemplateResponse('search.html', ctx(request, lang, q=q, rows=rows))

@app.get('/warehouses', response_class=HTMLResponse)
def warehouses_page(request: Request, lang: str = ''):
    if not require_user(request): return redirect_login()
    conn=get_conn(); rows=conn.execute("SELECT * FROM warehouses ORDER BY code").fetchall(); conn.close(); return templates.TemplateResponse('warehouses.html', ctx(request, lang, rows=rows))

@app.post('/warehouses/add')
def warehouses_add(request: Request, code: str = Form(...), name: str = Form('')):
    if not require_user(request): return redirect_login()
    conn=get_conn(); conn.execute("INSERT OR REPLACE INTO warehouses(code,name,active) VALUES(?,?,1)", (code.strip(), name.strip() or code.strip())); conn.commit(); conn.close(); return RedirectResponse('/warehouses', status_code=303)

@app.post('/warehouses/toggle')
def warehouses_toggle(request: Request, wid: int = Form(...)):
    if not require_user(request): return redirect_login()
    conn=get_conn(); conn.execute("UPDATE warehouses SET active=CASE active WHEN 1 THEN 0 ELSE 1 END WHERE id=?", (wid,)); conn.commit(); conn.close(); return RedirectResponse('/warehouses', status_code=303)

@app.get('/users', response_class=HTMLResponse)
def users_page(request: Request, lang: str = ''):
    if not require_user(request): return redirect_login()
    conn=get_conn(); rows=conn.execute("SELECT id,username,role,name,created_at FROM users ORDER BY id").fetchall(); conn.close(); return templates.TemplateResponse('users.html', ctx(request, lang, rows=rows))

@app.post('/users/add')
def users_add(request: Request, username: str = Form(...), password: str = Form(...), role: str = Form('operator'), name: str = Form('')):
    if not require_user(request): return redirect_login()
    conn=get_conn(); conn.execute("INSERT OR REPLACE INTO users(username,password_hash,role,name) VALUES(?,?,?,?)", (username.strip(), hash_password(password), role, name)); conn.commit(); conn.close(); return RedirectResponse('/users', status_code=303)

@app.get('/backup')
def backup(request: Request):
    if not require_user(request): return redirect_login()
    BACKUP_DIR.mkdir(exist_ok=True); dest = BACKUP_DIR / f"backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.db"; shutil.copy2(DB_PATH, dest)
    return FileResponse(dest, filename=dest.name, media_type='application/octet-stream')


def build_shipment_invoice_xlsx(shipment, rows):
    output = BytesIO()
    wb = Workbook()
    ws = wb.active
    ws.title = 'Накладная отправки'
    thin = Side(style='thin', color='D9D9D9')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    header_fill = PatternFill('solid', fgColor='FFFF00')
    total_fill = PatternFill('solid', fgColor='74F542')
    center = Alignment(horizontal='center', vertical='center', wrap_text=True)
    left = Alignment(horizontal='left', vertical='center')

    ws.merge_cells('A1:G1')
    ws['A1'] = 'ОБЩАЯ НАКЛАДНАЯ ОТПРАВКИ'
    ws['A1'].font = Font(bold=True, size=18)
    ws['A1'].alignment = center
    ws.append([])
    ws.append(['Код карго', shipment['cargo_code'], 'Дата', shipment['ship_date'], 'Документ', shipment['uid'], ''])
    ws.append(['Примечание', shipment['note'] or '', '', '', '', '', ''])
    ws.append([])
    headers = ['Город/Склад', '№ мешка', 'ID мешка', 'Статус мешка', 'Позиций', 'Кол-во', 'Сканирован']
    ws.append(headers)
    header_row = ws.max_row
    for c in ws[header_row]:
        c.font = Font(bold=True)
        c.fill = header_fill
        c.border = border
        c.alignment = center

    total_bags = 0
    total_qty = 0
    for r in rows:
        total_bags += 1
        total_qty += r['total_qty'] or 0
        ws.append([r['warehouse'], r['bag_number'], r['bag_code'], r['status'], r['positions'] or 0, r['total_qty'] or 0, r['scanned_at'] or ''])

    ws.append(['ИТОГО', total_bags, '', '', '', total_qty, ''])
    total_row = ws.max_row
    for c in ws[total_row]:
        c.fill = total_fill
        c.font = Font(bold=True)

    widths = [18, 12, 18, 14, 12, 12, 22]
    for idx, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(idx)].width = width
    for row in ws.iter_rows():
        for cell in row:
            cell.border = border
            cell.alignment = center if cell.column != 1 else left
    wb.save(output)
    output.seek(0)
    return output.getvalue()


def shipment_packing_rows(conn, shipment_uid):
    return conn.execute("""
        SELECT b.uid, b.bag_code, b.bag_number, b.warehouse,
               COALESCE(NULLIF(i.article,''),'UNKNOWN') article, COALESCE(NULLIF(i.size,''),'') size,
               SUM(i.qty) qty, COALESCE(p.legal_entity,'') legal_entity, p.price_yuan
        FROM shipments s
        JOIN shipment_bags sb ON s.id=sb.shipment_id
        JOIN bags b ON sb.bag_id=b.id
        JOIN bag_items i ON b.id=i.bag_id
        LEFT JOIN products p ON i.product_id=p.id
        WHERE s.uid=?
        GROUP BY b.uid, i.article, i.size, p.legal_entity, p.price_yuan
        ORDER BY b.warehouse, b.bag_number, i.article, i.size
    """, (shipment_uid,)).fetchall()


@app.get('/shipments', response_class=HTMLResponse)
def shipments_page(request: Request, lang: str = ''):
    if not require_user(request): return redirect_login()
    conn = get_conn()
    rows = conn.execute("""
        SELECT s.*, COUNT(DISTINCT sb.bag_id) bag_count, COALESCE(SUM(x.qty),0) total_qty
        FROM shipments s
        LEFT JOIN shipment_bags sb ON s.id=sb.shipment_id
        LEFT JOIN (SELECT bag_id, SUM(qty) qty FROM bag_items GROUP BY bag_id) x ON sb.bag_id=x.bag_id
        GROUP BY s.id
        ORDER BY s.created_at DESC
    """).fetchall()
    conn.close()
    return templates.TemplateResponse('shipments.html', ctx(request, lang, rows=rows))


@app.post('/shipments/create')
def shipments_create(request: Request, cargo_code: str = Form(...), ship_date: str = Form(...), note: str = Form('')):
    if not require_user(request): return redirect_login()
    uid = 'SHP-' + new_uid()
    user = current_user(request)
    conn = get_conn()
    conn.execute("INSERT INTO shipments(uid,cargo_code,ship_date,note,created_by) VALUES(?,?,?,?,?)", (uid, cargo_code.strip(), ship_date, note.strip(), user['username']))
    conn.commit(); conn.close()
    return RedirectResponse(f'/shipments/{uid}', status_code=303)


@app.get('/shipments/{uid}', response_class=HTMLResponse)
def shipment_detail(request: Request, uid: str, error: str = '', code: str = '', lang: str = ''):
    if not require_user(request): return redirect_login()
    conn = get_conn()
    shipment = conn.execute("SELECT * FROM shipments WHERE uid=?", (uid,)).fetchone()
    bags = []
    if shipment:
        bags = conn.execute("""
            SELECT b.*, sb.scanned_at, sb.operator, COALESCE(SUM(i.qty),0) total_qty, COUNT(DISTINCT i.id) positions
            FROM shipment_bags sb
            JOIN bags b ON sb.bag_id=b.id
            LEFT JOIN bag_items i ON b.id=i.bag_id
            WHERE sb.shipment_id=?
            GROUP BY b.id
            ORDER BY b.warehouse, b.bag_number
        """, (shipment['id'],)).fetchall()
    conn.close()
    return templates.TemplateResponse('shipment_detail.html', ctx(request, lang, shipment=shipment, bags=bags, error=error, code=code))


@app.post('/shipments/{uid}/scan_bag')
def shipment_scan_bag(request: Request, uid: str, bag_code: str = Form(...)):
    if not require_user(request): return redirect_login()
    bag_uid = parse_bag_uid(bag_code)
    if not bag_uid:
        return RedirectResponse(f'/shipments/{uid}?error=not_bag&code={quote(bag_code)}', status_code=303)
    conn = get_conn()
    shipment = conn.execute("SELECT * FROM shipments WHERE uid=?", (uid,)).fetchone()
    bag = conn.execute("SELECT * FROM bags WHERE uid=?", (bag_uid,)).fetchone()
    if not shipment or not bag:
        conn.close()
        return RedirectResponse(f'/shipments/{uid}?error=bag_not_found&code={quote(bag_code)}', status_code=303)
    existing_other = conn.execute("""
        SELECT s.uid, s.cargo_code FROM shipment_bags sb
        JOIN shipments s ON sb.shipment_id=s.id
        WHERE sb.bag_id=? AND s.uid<>?
        LIMIT 1
    """, (bag['id'], uid)).fetchone()
    if existing_other:
        conn.close()
        return RedirectResponse(f'/shipments/{uid}?error=bag_in_other&code={quote(existing_other["cargo_code"])}', status_code=303)
    conn.execute("INSERT OR IGNORE INTO shipment_bags(shipment_id,bag_id,operator) VALUES(?,?,?)", (shipment['id'], bag['id'], current_user(request)['username']))
    conn.execute("UPDATE bags SET status='in_shipment' WHERE id=? AND status!='closed_shipped'", (bag['id'],))
    conn.commit(); conn.close()
    return RedirectResponse(f'/shipments/{uid}', status_code=303)


@app.post('/shipments/{uid}/remove_bag')
def shipment_remove_bag(request: Request, uid: str, bag_uid: str = Form(...)):
    if not require_user(request): return redirect_login()
    conn = get_conn()
    shipment = conn.execute("SELECT * FROM shipments WHERE uid=?", (uid,)).fetchone()
    bag = conn.execute("SELECT * FROM bags WHERE uid=?", (bag_uid,)).fetchone()
    if shipment and bag:
        conn.execute("DELETE FROM shipment_bags WHERE shipment_id=? AND bag_id=?", (shipment['id'], bag['id']))
        conn.execute("UPDATE bags SET status='closed' WHERE id=? AND status='in_shipment'", (bag['id'],))
        conn.commit()
    conn.close()
    return RedirectResponse(f'/shipments/{uid}', status_code=303)


@app.post('/shipments/{uid}/delete')
def shipment_delete(request: Request, uid: str):
    if not require_user(request): return redirect_login()
    conn = get_conn()
    shipment = conn.execute("SELECT * FROM shipments WHERE uid=?", (uid,)).fetchone()
    if shipment:
        conn.execute("UPDATE bags SET status='closed' WHERE id IN (SELECT bag_id FROM shipment_bags WHERE shipment_id=?) AND status='in_shipment'", (shipment['id'],))
        conn.execute("DELETE FROM shipment_bags WHERE shipment_id=?", (shipment['id'],))
        conn.execute("DELETE FROM shipments WHERE id=?", (shipment['id'],))
        conn.commit()
    conn.close()
    return RedirectResponse('/shipments', status_code=303)


@app.get('/shipments/{uid}/invoice')
def shipment_invoice(request: Request, uid: str):
    if not require_user(request): return redirect_login()
    conn = get_conn()
    shipment = conn.execute("SELECT * FROM shipments WHERE uid=?", (uid,)).fetchone()
    if not shipment:
        conn.close(); return RedirectResponse('/shipments', status_code=303)
    rows = conn.execute("""
        SELECT b.warehouse, b.bag_number, b.bag_code, b.status, sb.scanned_at,
               COUNT(DISTINCT i.id) positions, COALESCE(SUM(i.qty),0) total_qty
        FROM shipment_bags sb
        JOIN bags b ON sb.bag_id=b.id
        LEFT JOIN bag_items i ON b.id=i.bag_id
        WHERE sb.shipment_id=?
        GROUP BY b.id
        ORDER BY b.warehouse, b.bag_number
    """, (shipment['id'],)).fetchall()
    conn.close()
    xlsx = build_shipment_invoice_xlsx(shipment, rows)
    filename = f"shipment_invoice_{shipment['cargo_code']}_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return StreamingResponse(BytesIO(xlsx), media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', headers={'Content-Disposition': f'attachment; filename={filename}'})


@app.get('/shipments/{uid}/packing')
def shipment_packing(request: Request, uid: str):
    if not require_user(request): return redirect_login()
    conn = get_conn()
    shipment = conn.execute("SELECT * FROM shipments WHERE uid=?", (uid,)).fetchone()
    if not shipment:
        conn.close(); return RedirectResponse('/shipments', status_code=303)
    rows = shipment_packing_rows(conn, uid)
    conn.close()
    xlsx = build_packing_xlsx(rows)
    filename = f"shipment_packing_{shipment['cargo_code']}_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    return StreamingResponse(BytesIO(xlsx), media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', headers={'Content-Disposition': f'attachment; filename={filename}'})


@app.post('/shipments/{uid}/close')
def shipment_close(request: Request, uid: str):
    if not require_user(request): return redirect_login()
    conn = get_conn()
    shipment = conn.execute("SELECT * FROM shipments WHERE uid=?", (uid,)).fetchone()
    if shipment:
        conn.execute("UPDATE shipments SET status='closed', closed_at=CURRENT_TIMESTAMP WHERE id=?", (shipment['id'],))
        conn.execute("UPDATE bags SET status='closed_shipped' WHERE id IN (SELECT bag_id FROM shipment_bags WHERE shipment_id=?)", (shipment['id'],))
        conn.commit()
    conn.close()
    return RedirectResponse(f'/shipments/{uid}', status_code=303)
