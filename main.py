import sqlite3
import datetime
from fastapi import FastAPI, Request, Form, HTTPException
from fastapi.responses import HTMLResponse, RedirectResponse, StreamingResponse
import uvicorn
import io

# Библиотека для генерации Excel
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

app = FastAPI()
DB_FILE = 'data/schedule.db'

# ==========================================
# 🔐 СИСТЕМА ПАРОЛЕЙ И ДОСТУПА
# ==========================================
PASSWORDS = {
    "director": "dir123",      
    "office": "off123",        
}
for i in range(1, 15):
    PASSWORDS[f"shop_{i}"] = f"shop{i}"

def get_current_user(request: Request):
    user = request.cookies.get("session_user")
    if not user or user not in PASSWORDS:
        return None
    return user

# ==========================================
# 📦 ИНИЦИАЛИЗАЦИЯ БАЗЫ ДАННЫХ
# ==========================================
def init_db():
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS employees (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            shop_id INTEGER NOT NULL,
            replacement_count INTEGER DEFAULT 0
        )
    ''')
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS schedules (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            employee_id INTEGER,
            date TEXT,
            status TEXT,
            FOREIGN KEY(employee_id) REFERENCES employees(id),
            UNIQUE(employee_id, date)
        )
    ''')
    
    cursor.execute("SELECT COUNT(*) FROM employees")
    if cursor.fetchone()[0] == 0:
        for shop in range(1, 15):
            for emp in range(1, 4):
                cursor.execute(
                    "INSERT INTO employees (name, shop_id) VALUES (?, ?)",
                    (f"Сотрудник {shop}-{emp}", shop)
                )
        conn.commit()
    conn.close()

init_db()

# ==========================================
# 🎨 СТИЛИ (ОФОРМЛЕНИЕ И ПОДДЕРЖКА ПЕЧАТИ)
# ==========================================
CSS_STYLES = """
<style>
    body { font-family: 'Segoe UI', sans-serif; margin: 0; padding: 20px; background: #f4f6f9; color: #333; }
    h1, h2, h3 { color: #2c3e50; }
    .container { max-width: 1200px; margin: 0 auto; }
    table { width: 100%; border-collapse: collapse; background: white; box-shadow: 0 2px 5px rgba(0,0,0,0.05); margin-bottom: 25px; border-radius: 6px; overflow: hidden; }
    th, td { padding: 12px; border: 1px solid #e0e0e0; text-align: center; }
    th { background: #34495e; color: white; font-weight: 600; }
    tr:nth-child(even) { background: #f9f9f9; }
    .status-select { padding: 6px 10px; border-radius: 4px; border: 1px solid #ccc; background: white; font-size: 14px; cursor: pointer; }
    .btn { padding: 10px 15px; background: #27ae60; color: white; border: none; border-radius: 4px; cursor: pointer; text-decoration: none; font-weight: bold; display: inline-block; }
    .btn-alert { background: #e74c3c; }
    .btn-nav { background: #2980b9; margin-right: 10px; }
    .btn-excel { background: #1f7244; margin-right: 10px; }
    .btn-print { background: #7f8c8d; }
    .card { background: white; padding: 20px; border-radius: 8px; box-shadow: 0 2px 4px rgba(0,0,0,0.08); margin-bottom: 20px; }
    .badge { padding: 4px 8px; border-radius: 12px; font-size: 12px; font-weight: bold; background: #e1f5fe; color: #0288d1; }
    .menu-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(180px, 1fr)); gap: 15px; margin-top: 20px; }
    .menu-link { display: block; padding: 15px; background: white; border: 1px solid #dcdde1; border-radius: 6px; text-align: center; text-decoration: none; color: #2c3e50; font-weight: bold; }
    .header-bar { display: flex; justify-content: space-between; align-items: center; background: white; padding: 15px 20px; border-radius: 8px; box-shadow: 0 2px 4px rgba(0,0,0,0.05); margin-bottom: 20px; }
    
    @media print {
        body { background: white; padding: 0; }
        .btn, .card, .header-bar, form, .status-select, h3 { display: none !important; }
        table { box-shadow: none; border: 1px solid black; }
        th { background: #ccc !important; color: black !important; }
        th, td { border: 1px solid black !important; }
    }
</style>
"""

def get_today_date():
    return datetime.date.today().strftime("%Y-%m-%d")

# ==========================================
# 🚪 СТРАНИЦА ВХОДА (ЛОГИН)
# ==========================================
@app.get("/login", response_class=HTMLResponse)
async def login_page(error: str = None):
    err_msg = f"<p style='color:red;'><b>{error}</b></p>" if error else ""
    shop_options = "".join([f"<option value='shop_{i}'>Магазин №{i}</option>" for i in range(1, 15)])
    return f"""
    <html>
    <head><title>Вход в систему</title>{CSS_STYLES}</head>
    <body style="display:flex; justify-content:center; align-items:center; height:100vh; background:#2c3e50;">
        <div class="card" style="width:100%; max-width:400px; padding:30px;">
            <h2 style="text-align:center; margin-top:0;">Авторизация</h2>
            {err_msg}
            <form action="/login" method="post" style="display:flex; flex-direction:column; gap:15px;">
                <div>
                    <label>Выберите роль:</label>
                    <select name="username" class="status-select" style="width:100%; padding:10px; margin-top:5px;">
                        <option value="director">Директор</option>
                        <option value="office">Центральный Офис</option>
                        {shop_options}
                    </select>
                </div>
                <div>
                    <label>Пароль:</label>
                    <input type="password" name="password" class="status-select" style="width:100%; padding:10px; margin-top:5px;" required>
                </div>
                <button type="submit" class="btn" style="width:100%; padding:12px;">Войти</button>
            </form>
        </div>
    </body>
    </html>
    """

@app.post("/login")
async def login(username: str = Form(...), password: str = Form(...)):
    if username in PASSWORDS and PASSWORDS[username] == password:
        response = RedirectResponse(url="/", status_code=303)
        response.set_cookie(key="session_user", value=username, max_age=86400)
        return response
    return RedirectResponse(url="/login?error=Incorrect password", status_code=303)

@app.get("/logout")
async def logout():
    response = RedirectResponse(url="/login", status_code=303)
    response.delete_cookie("session_user")
    return response

# ==========================================
# 🏠 РОУТЕР ПОЛНОМОЧИЙ
# ==========================================
@app.get("/", response_class=HTMLResponse)
async def main_router(request: Request, date: str = None):
    user = get_current_user(request)
    if not user:
        return RedirectResponse(url="/login", status_code=303)
    
    if user == "director" or user == "office":
        return await office_dashboard(user, date)
    elif user.startswith("shop_"):
        shop_id = int(user.split("_")[-1])
        return await shop_dashboard(shop_id, user, date)

# ==========================================
# ПАНЕЛЬ УПРАВЛЕНИЯ ОФИСА И ДИРЕКТОРА
# ==========================================

@app.get("/shop/{shop_id}", response_class=HTMLResponse)
async def office_view_shop(request: Request, shop_id: int, date: str = None):
    user = get_current_user(request)
    if not user:
        return RedirectResponse(url="/login", status_code=303)
        
    # Разрешаем просмотр только директору, офису или самому этому магазину
    if user != "director" and user != "office" and user != f"shop_{shop_id}":
        return HTMLResponse("Доступ запрещен к чужому филиалу", status_code=403)
        
    # Вызываем уже готовую функцию панели магазина, передавая параметры
    return await shop_dashboard(shop_id, user, date)

async def office_dashboard(role: str, date: str):
    target_date = date if date else get_today_date()
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    
    cursor.execute("""
        SELECT e.shop_id, e.name, e.replacement_count, s.status, e.id 
        FROM employees e
        LEFT JOIN schedules s ON e.id = s.employee_id AND s.date = ?
        ORDER BY e.shop_id ASC, e.id ASC
    """, (target_date,))
    data = cursor.fetchall()

    cursor.execute("""
        SELECT e.id, e.name, e.shop_id FROM employees e
        LEFT JOIN schedules s ON e.id = s.employee_id AND s.date = ?
        WHERE s.status = 'off' OR s.status IS NULL
    """, (target_date,))
    free_employees = cursor.fetchall()

    problem_shops = []
    for shop in range(1, 15):
        cursor.execute("SELECT COUNT(*) FROM employees e LEFT JOIN schedules s ON e.id = s.employee_id AND s.date = ? WHERE e.shop_id = ? AND (s.status = 'work' OR s.status IS NULL)", (target_date, shop))
        local_workers = cursor.fetchone()[0]
        cursor.execute("SELECT COUNT(*) FROM schedules WHERE date = ? AND status = ?", (target_date, f"work_shop_{shop}"))
        imported_workers = cursor.fetchone()[0]
        
        total = local_workers + imported_workers
        if total < 2:
            problem_shops.append((shop, total))

    alert_html = ""
    if problem_shops:
        alert_html = '<div class="card" style="border-left:5px solid #e74c3c; background:#fdf2f2;"><h3>Критическая нехватка персонала!</h3><ul>'
        for s_id, cnt in problem_shops:
            alert_html += f"<li>Магазин №{s_id}: на смене всего {cnt} чел. Требуется назначение замены!</li>"
        alert_html += "</ul></div>"

    director_panel = ""
    if role == "director":
        emp_options = "".join([f"<option value='{row[4]}'>{row[1]} (Маг. №{row[0]})</option>" for row in data])
        shop_options = "".join([f"<option value='{i}'>Магазин №{i}</option>" for i in range(1, 15)])
        director_panel = f"""
        <div class="card" style="border-left: 5px solid #9b59b6; display: flex; flex-direction: column; gap: 20px;">
            <div>
                <h3>Панель Директора: Перевод сотрудника НАВСЕГДА в другой филиал</h3>
                <form action="/director/transfer-employee" method="post" style="display:flex; gap:15px; align-items:center; flex-wrap:wrap; margin:0;">
                    <select name="emp_id" class="status-select">{emp_options}</select>
                    <span>перевести на постоянную основу в:</span>
                    <select name="new_shop" class="status-select">{shop_options}</select>
                    <button type="submit" class="btn" style="background:#9b59b6;">Подтвердить перевод</button>
                </form>
            </div>
            <div style="border-top: 1px solid #eee; padding-top: 15px;">
                <h3>Добавить нового сотрудника в штат</h3>
                <form action="/director/add-employee" method="post" style="display:flex; gap:15px; align-items:center; flex-wrap:wrap; margin:0;">
                    <input type="text" name="emp_name" class="status-select" placeholder="ФИО сотрудника" required style="min-width:250px;">
                    <span>зачислить в:</span>
                    <select name="shop_id" class="status-select">{shop_options}</select>
                    <button type="submit" class="btn" style="background:#2c3e50;">Создать сотрудника</button>
                </form>
            </div>
        </div>
        """

    replacement_options = "".join([f"<option value='{emp[0]}'>{emp[1]} (Маг. №{emp[2]})</option>" for emp in free_employees])
    shops_options = "".join([f"<option value='{i}'>Магазин №{i}</option>" for i in range(1, 15)])
    shops_links = "".join([f"<a href='/shop/{i}?date={target_date}' class='menu-link'>Магазин №{i}</a>" for i in range(1, 15)])
    role_title = "Директор" if role == "director" else "Центральный Офис"
    
    table_rows = ""
    for row in data:
        shop_id, name, replacements, status, emp_id = row
        status = status if status else "work"
        is_replacement = status.startswith("work_shop_")
        
        sel_work = "selected" if status == "work" else ""
        sel_off = "selected" if status == "off" else ""
        sel_abs = "selected" if status == "absent" else ""
        
        extra_opt = ""
        style_attr = ""
        if is_replacement:
            t_num = status.split("_")[-1]
            extra_opt = f"<option value='{status}' selected>Замена в Маг. №{t_num}</option>"
            style_attr = "style='background:#e1f5fe; border-color:#0288d1;'"

        table_rows += f"""
        <tr>
            <td><b>Магазин №{shop_id}</b></td>
            <td>{name}</td>
            <td><span class="badge">{replacements} смен</span></td>
            <td>
                <form action="/set-status" method="post" style="margin:0;">
                    <input type="hidden" name="emp_id" value="{emp_id}">
                    <input type="hidden" name="redirect_url" value="/?date={target_date}">
                    <input type="hidden" name="date" value="{target_date}">
                    <select name="status" onchange="this.form.submit()" class="status-select" {style_attr}>
                        <option value="work" {sel_work}>Работает</option>
                        <option value="off" {sel_off}>Выходной</option>
                        <option value="absent" {sel_abs}>Болен/Отпуск</option>
                        {extra_opt}
                    </select>
                </form>
            </td>
        </tr>
        """

    conn.close()
    return f"""
    <html>
    <head><title>Панель управления</title>{CSS_STYLES}</head>
    <body>
        <div class="container">
            <div class="header-bar">
                <span>Роль: <b>{role_title}</b></span>
                <div>
                    <a href="/excel/all?date={target_date}" class="btn btn-excel">Экспорт всей сети</a>
                    <a href="/print/all?date={target_date}" target="_blank" class="btn btn-print">🖨️ Печать всей сети</a>
                    <a href="/logout" class="btn btn-alert" style="margin-left:15px;">Выйти</a>
                </div>
            </div>
            <h1>Сводный график сети: {target_date}</h1>
            <div class="card" style="background:#34495e; color:white;">
                <form method="get" action="/shop/{shop_id}" style="margin:0; display:flex; align-items:center; gap:15px;">
                    <label>Выбрать дату: </label>
                    <input type="date" name="date" value="{target_date}" class="status-select" onchange="this.form.submit()">
                </form>
            </div>
            {alert_html}
            {director_panel}
            <div class="card" style="border-left: 5px solid #2980b9;">
                <h3>Ручное назначение сотрудника на замену</h3>
                <form action="/office/assign-replacement" method="post" style="display: flex; gap: 15px; align-items: center; flex-wrap: wrap;">
                    <input type="hidden" name="date" value="{target_date}">
                    <label>Сотрудник:</label>
                    <select name="emp_id" class="status-select">
                        {f"<option value=''>Нет свободных людей</option>" if not free_employees else replacement_options}
                    </select>
                    <label>Направить в:</label>
                    <select name="target_shop" class="status-select">{shops_options}</select>
                    <button type="submit" class="btn btn-nav" {"disabled" if not free_employees else ""}>Назначить</button>
                </form>
            </div>
            <div class="card">
                <h3>Перейти к магазинам:</h3>
                <div class="menu-grid">{shops_links}</div>
            </div>
            <h2>Сводная таблица</h2>
            <table>
                <tr><th>Магазин</th><th>Сотрудник</th><th>Счетчик замен</th><th>Статус</th></tr>
                {table_rows}
            </table>
        </div>
    </body>
    </html>
    """

# ==========================================
# 🏪 ПАНЕЛЬ МАГАЗИНА (ИЗОЛИРОВАННАЯ С КАЛЕНДАРЕМ)
# ==========================================
async def shop_dashboard(shop_id: int, role: str, date: str):
    target_date = date if date else get_today_date()
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    
    # Исправленный SQL: вытягиваем e.replacement_count для счетчика замен
    cursor.execute("""
        SELECT e.id, e.name, e.shop_id, s.status, e.replacement_count 
        FROM employees e
        LEFT JOIN schedules s ON e.id = s.employee_id AND s.date = ?
        WHERE e.shop_id = ? OR s.status = ?
    """, (target_date, shop_id, f"work_shop_{shop_id}"))
    employees = cursor.fetchall()
    conn.close()

    # Фикс перекидывания: определяем, куда слать форму календаря
    if role == "director" or role == "office":
        form_action = f"/shop/{shop_id}"
    else:
        form_action = "/"

    # Кнопка возврата в админку для Директора и Офиса
    back_to_office_btn = ""
    if role == "director" or role == "office":
        back_to_office_btn = f"<a href='/?date={target_date}' class='btn btn-nav' style='margin-right:15px;'>⬅️ В общую панель</a>"

    table_rows = ""
    for emp in employees:
        emp_id, name, emp_shop_id, status, replacements = emp[0], emp[1], emp[2], emp[3], emp[4]
        status = status if status else "work"
        is_guest = emp_shop_id != shop_id
        
        # Вывод количества замен вместо плашки "Местный"
        if is_guest:
            repl_lbl = '<span class="badge" style="background:#e1f5fe; color:#0288d1;">Текущая замена</span>'
        else:
            repl_lbl = f'<span class="badge">{replacements} смен</span>'

        sel_work = "selected" if status == "work" else ""
        sel_off = "selected" if status == "off" else ""
        sel_abs = "selected" if status == "absent" else ""
        
        # Фикс перекидывания: адрес возврата после смены статуса («Работаю»/«Выходной»)
        if role == "director" or role == "office":
            r_url = f"/shop/{shop_id}?date={target_date}"
        else:
            r_url = f"/?date={target_date}"

        status_td = ""
        if status.startswith("work_shop_") and not is_guest:
            t_num = status.split("_")[-1]
            status_td = f"Перенаправлен в Маг. №{t_num}"
        elif is_guest:
            status_td = "🟢 На замене в этом магазине"
        else:
            status_td = f"""
            <form action="/set-status" method="post" style="margin:0;">
                <input type="hidden" name="emp_id" value="{emp_id}">
                <input type="hidden" name="redirect_url" value="{r_url}">
                <input type="hidden" name="date" value="{target_date}">
                <select name="status" onchange="this.form.submit()" class="status-select">
                    <option value="work" {sel_work}>Работаю</option>
                    <option value="off" {sel_off}>Выходной</option>
                    <option value="absent" {sel_abs}>Болен/Отпуск</option>
                </select>
            </form>
            """

        table_rows += f"""
        <tr>
            <td style="text-align:left; padding-left:20px;">👤 {name}</td>
            <td>{repl_lbl}</td>
            <td>{status_td}</td>
        </tr>
        """

    return f"""
    <html>
    <head><title>Магазин №{shop_id}</title>{CSS_STYLES}</head>
    <body>
        <div class="container">
            <div class="header-bar">
                <span>Авторизация: <b>Магазин №{shop_id}</b></span>
                <div>
                    {back_to_office_btn}
                    <a href="/excel/shop?shop_id={shop_id}&date={target_date}" class="btn btn-excel">📊 Excel магазина</a>
                    <a href="/print/shop?shop_id={shop_id}&date={target_date}" target="_blank" class="btn btn-print">🖨️ Распечатать табель</a>
                    <a href="/logout" class="btn btn-alert" style="margin-left:15px;">Выйти</a>
                </div>
            </div>

            <h1>Панель Магазина №{shop_id}</h1>
            
            <div class="card" style="background:#34495e; color:white;">
                <form method="get" action="{form_action}" style="margin:0; display:flex; align-items:center; gap:15px;">
                    <label>Выбрать рабочий день на календаре:</label>
                    <input type="date" name="date" value="{target_date}" class="status-select" onchange="this.form.submit()" style="font-weight:bold; color:#333;">
                </form>
            </div>

            <h2 style="margin-top:20px;">График сотрудников на дату: {target_date}</h2>
            <table>
                <tr><th>Сотрудник</th><th>Количество замен</th><th>Статус</th></tr>
                {table_rows}
            </table>
        </div>
    </body>
    </html>
    """

# ==========================================
# ОБРАБОТЧИКИ ДЕЙСТВИЙ (ЭНДПОИНТЫ)
# ==========================================
@app.post("/set-status")
async def set_status(emp_id: int = Form(...), status: str = Form(...), date: str = Form(...), redirect_url: str = Form(...)):
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    cursor.execute("INSERT INTO schedules (employee_id, date, status) VALUES (?, ?, ?) ON CONFLICT(employee_id, date) DO UPDATE SET status = excluded.status", (emp_id, date, status))
    conn.commit()
    conn.close()
    return RedirectResponse(url=redirect_url, status_code=303)

@app.post("/office/assign-replacement")
async def assign_replacement(request: Request, emp_id: int = Form(...), target_shop: int = Form(...), date: str = Form(...)):
    user = get_current_user(request)
    if user != "director" and user != "office":
        raise HTTPException(status_code=403, detail="Forbidden")
        
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    cursor.execute("UPDATE employees SET replacement_count = replacement_count + 1 WHERE id = ?", (emp_id,))
    cursor.execute("INSERT INTO schedules (employee_id, date, status) VALUES (?, ?, ?) ON CONFLICT(employee_id, date) DO UPDATE SET status = excluded.status", (emp_id, date, f"work_shop_{target_shop}"))
    conn.commit()
    conn.close()
    return RedirectResponse(url=f"/?date={date}", status_code=303)

@app.post("/director/transfer-employee")
async def transfer_employee(request: Request, emp_id: int = Form(...), new_shop: int = Form(...)):
    user = get_current_user(request)
    if user != "director":
        raise HTTPException(status_code=403, detail="Forbidden")
        
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    cursor.execute("UPDATE employees SET shop_id = ? WHERE id = ?", (new_shop, emp_id))
    conn.commit()
    conn.close()
    return RedirectResponse(url="/", status_code=303)

@app.post("/director/add-employee")
async def add_employee(request: Request, emp_name: str = Form(...), shop_id: int = Form(...)):
    user = get_current_user(request)
    if user != "director":
        raise HTTPException(status_code=403, detail="Forbidden")
        
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    cursor.execute("INSERT INTO employees (name, shop_id) VALUES (?, ?)", (emp_name, shop_id))
    conn.commit()
    conn.close()
    return RedirectResponse(url="/", status_code=303)

# ==========================================
# 📊 ОФИЦИАЛЬНЫЙ ТАБЕЛЬ EXCEL НА ВЕСЬ МЕСЯЦ (С ДНЯМИ НЕДЕЛИ)
# ==========================================
import calendar
import os
from fastapi.responses import FileResponse

def generate_monthly_excel(year: int, month: int, data_dict, title_text, is_single_shop=False):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Табель"
    
    # Количество дней в выбранном месяце
    num_days = calendar.monthrange(year, month)[1]
    month_name = ["Январь", "Февраль", "Март", "Апрель", "Май", "Июнь", "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"][month - 1]
    days_of_week_names = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]
    
    # Стилизация таблицы
    font_title = Font(name='Segoe UI', size=14, bold=True, color='1A252F')
    font_header = Font(name='Segoe UI', size=10, bold=True, color='FFFFFF')
    font_data = Font(name='Segoe UI', size=10)
    font_bold = Font(name='Segoe UI', size=10, bold=True)
    
    fill_header = PatternFill(start_color='2C3E50', end_color='2C3E50', fill_type='solid')
    fill_weekend = PatternFill(start_color='EAEDED', end_color='EAEDED', fill_type='solid') # Серый для выходных (Сб/Вс)
    fill_alert = PatternFill(start_color='FDEDEC', end_color='FDEDEC', fill_type='solid') # Розоватый для пропусков
    
    thin_side = Side(style='thin', color='7F8C8D')
    thick_side = Side(style='medium', color='2C3E50')
    border_data = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    border_total = Border(left=thin_side, right=thin_side, top=thick_side, bottom=thick_side)

    # 1. Заголовок документа
    ws.append([f"{title_text} за {month_name} {year} г."])
    ws.cell(row=1, column=1).font = font_title
    ws.append([]) # Пустая строка
    
    # 2. Формируем двухстрочную шапку таблицы (Строка 3: Числа, Строка 4: Дни недели)
    first_col_name = "Магазин" if not is_single_shop else "ФИО Сотрудника"
    second_col_name = "ФИО Сотрудника" if not is_single_shop else "Тип"
    
    # Объединяем ячейки для названий колонок по вертикали (строки 3 и 4)
    ws.cell(row=3, column=1, value=first_col_name)
    ws.cell(row=3, column=2, value=second_col_name)
    ws.merge_cells(start_row=3, start_column=1, end_row=4, end_column=1)
    ws.merge_cells(start_row=3, start_column=2, end_row=4, end_column=2)
    
    # Индексы колонок, которые являются выходными (Сб и Вс)
    weekend_cols = []
    
    # Заполняем календарную сетку днями
    for day in range(1, num_days + 1):
        col_idx = 2 + day
        ws.cell(row=3, column=col_idx, value=day)
        
        # Определяем день недели и записываем в строку 4
        weekday_num = calendar.weekday(year, month, day)
        ws.cell(row=4, column=col_idx, value=days_of_week_names[weekday_num])
        
        # Если это Суббота (5) или Воскресенье (6) — запоминаем колонку
        if weekday_num == 5 or weekday_num == 6:
            weekend_cols.append(col_idx)
            
    # Добавляем колонки итогов
    total_headers = ["Всего Я", "Всего В", "Всего Б", "Всего З"]
    for i, h_text in enumerate(total_headers):
        t_col_idx = 2 + num_days + 1 + i
        ws.cell(row=3, column=t_col_idx, value=h_text)
        ws.merge_cells(start_row=3, start_column=t_col_idx, end_row=4, end_column=t_col_idx)

    # Применяем стили заголовков ко всем ячейкам строк 3 и 4
    for r_idx in [3, 4]:
        for c_idx in range(1, 2 + num_days + len(total_headers) + 1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.font = font_header
            cell.fill = fill_header
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            cell.border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
            
    # Выделяем субботы и воскресенья более темным тоном в шапке
    for c_idx in weekend_cols:
        ws.cell(row=3, column=c_idx).fill = PatternFill(start_color='34495E', end_color='34495E', fill_type='solid')
        ws.cell(row=4, column=c_idx).fill = PatternFill(start_color='34495E', end_color='34495E', fill_type='solid')
    
    # 3. Заполняем строки данными сотрудников и считаем итоги
    start_row = 5
    for emp_key, days_dict in data_dict.items():
        row_cells = []
        if not is_single_shop:
            shop_id, emp_name = emp_key
            row_cells.extend([f"Магазин №{shop_id}", emp_name])
        else:
            emp_name, emp_type = emp_key
            row_cells.extend([emp_name, emp_type])
            
        count_work, count_off, count_absent, count_repl = 0, 0, 0, 0
        
        for day in range(1, num_days + 1):
            date_str = f"{year}-{month:02d}-{day:02d}"
            status = days_dict.get(date_str, "work")
            
            if status == "work":
                code = "Я"
                count_work += 1
            elif status == "off":
                code = "В"
                count_off += 1
            elif status == "absent":
                code = "Б"
                count_absent += 1
            elif status.startswith("work_shop_"):
                t_num = status.split("_")[-1]
                if is_single_shop and days_dict.get(f"{date_str}_is_guest"):
                    code = "ПЗ"
                    count_work += 1
                else:
                    code = f"З-{t_num}"
                    count_repl += 1
            else:
                code = "Я"
                count_work += 1
                
            row_cells.append(code)
            
        row_cells.extend([count_work, count_off, count_absent, count_repl])
        ws.append(row_cells)
        
    # 4. Финальное красивое форматирование и подсветка календарной сетки
    end_row = ws.max_row
    for r_idx in range(start_row, end_row + 1):
        for c_idx in range(1, 2 + num_days + len(total_headers) + 1):
            cell = ws.cell(row=r_idx, column=c_idx)
            cell.font = font_data
            cell.border = border_data
            cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Если это колонка субботы или воскресенья, подсвечиваем серым фоном
            if c_idx in weekend_cols and c_idx <= (2 + num_days):
                cell.fill = fill_weekend
            
            # Подсветка условных обозначений (В, Б, З) поверх основного фона
            val = str(cell.value)
            if val in ["В", "Б"] or "З-" in val:
                cell.fill = fill_alert
            elif val in ["Я", "ПЗ"]:
                cell.font = font_bold
                
        # Стилизуем ячейки общего подсчета в конце строки (Всего Я, В, Б, З)
        for t_col in range(2 + num_days + 1, 2 + num_days + 5):
            t_cell = ws.cell(row=r_idx, column=t_col)
            t_cell.font = font_bold
            t_cell.border = border_total

    # Настройка ширины колонок
    ws.column_dimensions['A'].width = 16
    ws.column_dimensions['B'].width = 25
    if is_single_shop:
        ws.column_dimensions['B'].width = 16
        
    for d_col in range(3, num_days + 3):
        col_letter = openpyxl.utils.get_column_letter(d_col)
        ws.column_dimensions[col_letter].width = 5
        
    tmp_filename = "data/tmp_report.xlsx"
    wb.save(tmp_filename)
    return tmp_filename

@app.get("/excel/all")
async def excel_all(request: Request, date: str):
    user = get_current_user(request)
    if not user or user not in ["director", "office"]:
        return HTMLResponse("Доступ запрещен", status_code=403)
        
    try:
        year, month, _ = map(int, date.split("-"))
    except:
        return HTMLResponse("Неверный формат даты", status_code=400)
        
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    cursor.execute("SELECT id, name, shop_id FROM employees ORDER BY shop_id ASC, id ASC")
    employees = cursor.fetchall()
    
    month_filter = f"{year}-{month:02d}-%"
    cursor.execute("SELECT employee_id, date, status FROM schedules WHERE date LIKE ?", (month_filter,))
    schedules = cursor.fetchall()
    conn.close()
    
    data_dict = {}
    emp_map = {}
    for emp_id, name, shop_id in employees:
        key = (shop_id, name)
        data_dict[key] = {}
        emp_map[emp_id] = key
        
    for emp_id, s_date, status in schedules:
        if emp_id in emp_map:
            key = emp_map[emp_id]
            data_dict[key][s_date] = status
            
    file_path = generate_monthly_excel(year, month, data_dict, "Сводный официальный табель учета рабочего времени")
    
    return FileResponse(
        path=file_path, 
        filename=f"all_network_report_{year}_{month}.xlsx",
        media_type="application/octet-stream",
        headers={"Content-Disposition": f"attachment; filename=all_network_report_{year}_{month}.xlsx"}
    )

@app.get("/excel/shop")
async def excel_shop(request: Request, shop_id: int, date: str):
    user = get_current_user(request)
    if not user:
        return HTMLResponse("Доступ запрещен", status_code=403)
        
    try:
        year, month, _ = map(int, date.split("-"))
    except:
        return HTMLResponse("Неверный формат даты", status_code=400)
        
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    
    # 1. Загружаем ТОЛЬКО постоянных сотрудников конкретного магазина
    cursor.execute("SELECT id, name, shop_id FROM employees WHERE shop_id = ? ORDER BY id ASC", (shop_id,))
    local_employees = cursor.fetchall()
    
    # 2. Достаем все статусы смен постоянных сотрудников за месяц
    month_filter = f"{year}-{month:02d}-%"
    emp_ids = [r[0] for r in local_employees]
    
    schedules = []
    if emp_ids:
        placeholders = ",".join("?" for _ in emp_ids)
        cursor.execute(f"SELECT employee_id, date, status FROM schedules WHERE date LIKE ? AND employee_id IN ({placeholders})", (month_filter, *emp_ids))
        schedules = cursor.fetchall()
        
    # 3. Отдельно выгружаем историю замен: КТО и КОГДА приезжал в этот магазин за месяц
    cursor.execute("""
        SELECT s.date, e.name, e.shop_id 
        FROM schedules s
        JOIN employees e ON s.employee_id = e.id
        WHERE s.date LIKE ? AND s.status = ?
        ORDER BY s.date ASC
    """, (month_filter, f"work_shop_{shop_id}"))
    replacements_history = cursor.fetchall()
    conn.close()
    
    # 4. Формируем структуру под основной табель местных сотрудников
    data_dict = {}
    emp_lookup = {}
    for emp_id, name, orig_shop_id in local_employees:
        key = (name, "🏠 Местный")
        data_dict[key] = {}
        emp_lookup[emp_id] = key
        
    for emp_id, s_date, status in schedules:
        if emp_id in emp_lookup:
            key = emp_lookup[emp_id]
            data_dict[key][s_date] = status

    # 5. Генерируем базовый табель через общую функцию
    file_path = generate_monthly_excel(year, month, data_dict, f"Официальный табель расписания Магазина №{shop_id}", is_single_shop=True)
    
    # 6. Открываем сгенерированный файл, чтобы ДОПИСАТЬ вниз таблицу замен
    wb = openpyxl.load_workbook(file_path)
    ws = wb.active
    
    # Стили для таблицы замен
    font_sub_title = Font(name='Segoe UI', size=12, bold=True, color='2C3E50')
    font_sub_header = Font(name='Segoe UI', size=10, bold=True, color='FFFFFF')
    font_sub_data = Font(name='Segoe UI', size=10)
    fill_sub_header = PatternFill(start_color='34495E', end_color='34495E', fill_type='solid')
    thin_border = Border(left=Side(style='thin', color='7F8C8D'), right=Side(style='thin', color='7F8C8D'), top=Side(style='thin', color='7F8C8D'), bottom=Side(style='thin', color='7F8C8D'))
    
    # Находим свободную строчку в самом низу документа (отступаем 3 строки от основного табеля)
    current_row = ws.max_row + 4
    
    # Заголовок блока привлеченных сотрудников
    ws.cell(row=current_row, column=1, value="📋 Сведения о привлеченных сотрудниках на замены в этом месяце:").font = font_sub_title
    current_row += 2
    
    # Шапка таблицы замен
    sub_headers = ["Дата смены", "ФИО Сотрудника", "Из какого филиала прикомандирован"]
    for c_num, h_text in enumerate(sub_headers, 1):
        cell = ws.cell(row=current_row, column=c_num, value=h_text)
        cell.font = font_sub_header
        cell.fill = fill_sub_header
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = thin_border
    
    # Объединяем ячейки шапки по ширине для читаемости
    ws.merge_cells(start_row=current_row, start_column=3, end_row=current_row, end_column=5)
    current_row += 1
    
    # Заполняем данными
    if replacements_history:
        for r_date, r_name, from_shop_id in replacements_history:
            # Превращаем дату из YYYY-MM-DD в красивый формат DD.MM.YYYY
            try:
                formatted_date = datetime.datetime.strptime(r_date, "%Y-%m-%d").strftime("%d.%m.%Y")
            except:
                formatted_date = r_date
                
            ws.cell(row=current_row, column=1, value=formatted_date)
            ws.cell(row=current_row, column=2, value=r_name)
            ws.cell(row=current_row, column=3, value=f"Магазин №{from_shop_id}")
            
            # Объединяем ячейки данных для третьей колонки в соответствии с шапкой
            ws.merge_cells(start_row=current_row, start_column=3, end_row=current_row, end_column=5)
            
            # Стилизуем строку данных
            for col_idx in range(1, 4):
                d_cell = ws.cell(row=current_row, column=col_idx)
                d_cell.font = font_sub_data
                d_cell.alignment = Alignment(horizontal='center', vertical='center')
                d_cell.border = thin_border
            current_row += 1
    else:
        # Если замен в этом месяце не было
        ws.cell(row=current_row, column=1, value="В выбранном месяце сотрудники из других магазинов не привлекались")
        ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=5)
        ws.cell(row=current_row, column=1).font = Font(name='Segoe UI', size=10, italic=True)
        ws.cell(row=current_row, column=1).alignment = Alignment(horizontal='left')
    
    # Сохраняем и перезаписываем наш файл отчета
    wb.save(file_path)
    
    return FileResponse(
        path=file_path, 
        filename=f"shop_{shop_id}_report_{year}_{month}.xlsx",
        media_type="application/octet-stream",
        headers={"Content-Disposition": f"attachment; filename=shop_{shop_id}_report_{year}_{month}.xlsx"}
    )

# ==========================================
# 🖨️ СИСТЕМА ОФИЦИАЛЬНОЙ ПЕЧАТИ ТАБЕЛЯ
# ==========================================
@app.get("/print/all")
async def print_all_schedule(request: Request, date: str):
    user = get_current_user(request)
    if not user or user not in ["director", "office"]:
        return HTMLResponse("Доступ запрещен", status_code=403)
        
    try:
        year, month, _ = map(int, date.split("-"))
    except:
        return HTMLResponse("Неверный формат даты", status_code=400)
        
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    cursor.execute("SELECT id, name, shop_id FROM employees ORDER BY shop_id ASC, id ASC")
    employees = cursor.fetchall()
    
    month_filter = f"{year}-{month:02d}-%"
    cursor.execute("SELECT employee_id, date, status FROM schedules WHERE date LIKE ?", (month_filter,))
    schedules = cursor.fetchall()
    conn.close()
    
    data_dict = {}
    emp_map = {}
    for emp_id, name, shop_id in employees:
        key = (shop_id, name)
        data_dict[key] = {}
        emp_map[emp_id] = key
        
    for emp_id, s_date, status in schedules:
        if emp_id in emp_map:
            key = emp_map[emp_id]
            data_dict[key][s_date] = status

    num_days = calendar.monthrange(year, month)[1]
    days_of_week_names = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]
    month_name = ["Январь", "Февраль", "Март", "Апрель", "Май", "Июнь", "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"][month - 1]

    # Генерируем чистый HTML-табель, адаптированный под альбомный лист А4
    print_html = f"""
    <html>
    <head>
        <title>Печать табеля за {month_name}</title>
        <style>
            @page {{ size: landscape; margin: 10mm; }}
            body {{ font-family: 'Segoe UI', Arial, sans-serif; margin: 0; padding: 0; font-size: 11px; }}
            h2 {{ text-align: center; color: #2c3e50; margin-bottom: 20px; }}
            table {{ width: 100%; border-collapse: collapse; page-break-inside: auto; }}
            tr {{ page-break-inside: avoid; page-break-after: auto; }}
            th, td {{ border: 1px solid #333; padding: 5px; text-align: center; }}
            th {{ background-color: #f2f4f4; font-weight: bold; }}
            .weekend {{ background-color: #eaeded !important; -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
            .alert-fill {{ background-color: #fdedec !important; -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
            .bold-text {{ font-weight: bold; }}
        </style>
    </head>
    <body onload="window.print()">
        <h2>Сводный официальный табель учета рабочего времени за {month_name} {year} г.</h2>
        <table>
            <tr>
                <th rowspan="2">Магазин</th>
                <th rowspan="2">ФИО Сотрудника</th>
    """
    
    # Строка чисел месяца
    for day in range(1, num_days + 1):
        print_html += f"<th>{day}</th>"
    print_html += '<th rowspan="2">Я</th><th rowspan="2">В</th><th rowspan="2">Б</th><th rowspan="2">З</th></tr><tr>'
    
    # Строка дней недели
    weekend_indices = []
    for day in range(1, num_days + 1):
        w_idx = calendar.weekday(year, month, day)
        print_html += f"<th>{days_of_week_names[w_idx]}</th>"
        if w_idx in [5, 6]:
            weekend_indices.append(day)
    print_html += "</tr>"

    # Заполняем строки данными
    for (shop_id, emp_name), days_dict in data_dict.items():
        print_html += f"<tr><td><b>Маг. №{shop_id}</b></td><td style='text-align:left;'>{emp_name}</td>"
        c_work, c_off, c_abs, c_rep = 0, 0, 0, 0
        
        for day in range(1, num_days + 1):
            d_str = f"{year}-{month:02d}-{day:02d}"
            status = days_dict.get(d_str, "work")
            is_wk = day in weekend_indices
            bg_class = " class='weekend'" if is_wk else ""
            
            if status == "work": code = "Я"; c_work += 1
            elif status == "off": code = "В"; c_off += 1; bg_class = " class='alert-fill'"
            elif status == "absent": code = "Б"; c_abs += 1; bg_class = " class='alert-fill'"
            elif status.startswith("work_shop_"):
                t_num = status.split("_")[-1]
                code = f"З-{t_num}"; c_rep += 1; bg_class = " class='alert-fill'"
            else: code = "Я"; c_work += 1
                
            print_html += f"<td{bg_class}>{code}</td>"
            
        print_html += f"<td class='bold-text'>{c_work}</td><td class='bold-text'>{c_off}</td><td class='bold-text'>{c_abs}</td><td class='bold-text'>{c_rep}</td></tr>"

    print_html += "</table></body></html>"
    return HTMLResponse(content=print_html)

@app.get("/print/shop")
async def print_shop_schedule(request: Request, shop_id: int, date: str):
    user = get_current_user(request)
    if not user:
        return HTMLResponse("Доступ запрещен. Авторизуйтесь.", status_code=403)
        
    if user.startswith("shop_") and int(user.split("_")[-1]) != shop_id:
        return HTMLResponse("Доступ запрещен к чужому магазину", status_code=403)
        
    try:
        year, month, _ = map(int, date.split("-"))
    except:
        return HTMLResponse("Неверный формат даты", status_code=400)
        
    conn = sqlite3.connect(DB_FILE)
    cursor = conn.cursor()
    
    # 1. Загружаем постоянных сотрудников этого магазина
    cursor.execute("SELECT id, name, shop_id FROM employees WHERE shop_id = ? ORDER BY id ASC", (shop_id,))
    local_employees = cursor.fetchall()
    
    # 2. Достаем их статусы
    month_filter = f"{year}-{month:02d}-%"
    emp_ids = [r[0] for r in local_employees]
    schedules = []
    if emp_ids:
        placeholders = ",".join("?" for _ in emp_ids)
        cursor.execute(f"SELECT employee_id, date, status FROM schedules WHERE date LIKE ? AND employee_id IN ({placeholders})", (month_filter, *emp_ids))
        schedules = cursor.fetchall()
        
    # 3. Загружаем историю замен (кто приезжал в этот магазин)
    cursor.execute("""
        SELECT s.date, e.name, e.shop_id 
        FROM schedules s
        JOIN employees e ON s.employee_id = e.id
        WHERE s.date LIKE ? AND s.status = ?
        ORDER BY s.date ASC
    """, (month_filter, f"work_shop_{shop_id}"))
    replacements_history = cursor.fetchall()
    conn.close()
    
    data_dict = {}
    emp_lookup = {}
    for emp_id, name, orig_shop_id in local_employees:
        key = name # Теперь ключ — просто имя сотрудника, тип убрали
        data_dict[key] = {}
        emp_lookup[emp_id] = key
        
    for emp_id, s_date, status in schedules:
        if emp_id in emp_lookup:
            key = emp_lookup[emp_id]
            data_dict[key][s_date] = status

    num_days = calendar.monthrange(year, month)[1] # Исправлен баг с кортежем [1]
    days_of_week_names = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]
    month_name = ["Январь", "Февраль", "Март", "Апрель", "Май", "Июнь", "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"][month - 1]

    print_html = f"""
    <html>
    <head>
        <title>Печать табеля Магазина №{shop_id}</title>
        <style>
            @page {{ size: landscape; margin: 10mm; }}
            body {{ font-family: 'Segoe UI', Arial, sans-serif; margin: 0; padding: 0; font-size: 11px; }}
            h2 {{ text-align: center; color: #2c3e50; margin-bottom: 20px; }}
            table {{ width: 100%; border-collapse: collapse; margin-bottom: 30px; }}
            th, td {{ border: 1px solid #333; padding: 6px; text-align: center; }}
            th {{ background-color: #f2f4f4; font-weight: bold; }}
            .weekend {{ background-color: #eaeded !important; -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
            .alert-fill {{ background-color: #fdedec !important; -webkit-print-color-adjust: exact; print-color-adjust: exact; }}
            .bold-text {{ font-weight: bold; }}
        </style>
    </head>
    <body onload="window.print()">
        <h2>Официальный табель расписания Магазина №{shop_id} за {month_name} {year} г.</h2>
        <table>
            <tr>
                <th rowspan="2">ФИО Сотрудника</th>
    """
    # МЫ УБРАЛИ <th rowspan="2">Тип</th> ИЗ СТРОКИ ВЫШЕ
    
    for day in range(1, num_days + 1):
        print_html += f"<th>{day}</th>"
    print_html += '<th rowspan="2">Я</th><th rowspan="2">В</th><th rowspan="2">Б</th><th rowspan="2">З</th></tr><tr>'
    
    weekend_indices = []
    for day in range(1, num_days + 1):
        w_idx = calendar.weekday(year, month, day)
        print_html += f"<th>{days_of_week_names[w_idx]}</th>"
        if w_idx == 5 or w_idx == 6:
            weekend_indices.append(day)
    print_html += "</tr>"

    for emp_name, days_dict in data_dict.items():
        # МЫ УБРАЛИ ОТОБРАЖЕНИЕ КЛАССА ТИПА ИЗ СТРОКИ НИЖЕ <td>{emp_type}</td>
        print_html += f"<tr><td style='text-align:left; font-weight:bold; padding-left:10px;'>{emp_name}</td>"
        c_work, c_off, c_abs, c_rep = 0, 0, 0, 0
        
        for day in range(1, num_days + 1):
            d_str = f"{year}-{month:02d}-{day:02d}"
            status = days_dict.get(d_str, "work")
            is_wk = day in weekend_indices
            bg_class = " class='weekend'" if is_wk else ""
            
            if status == "work": code = "Я"; c_work += 1
            elif status == "off": code = "В"; c_off += 1; bg_class = " class='alert-fill'"
            elif status == "absent": code = "Б"; c_abs += 1; bg_class = " class='alert-fill'"
            elif status.startswith("work_shop_"):
                t_num = status.split("_")[-1]
                code = f"З-{t_num}"; c_rep += 1; bg_class = " class='alert-fill'"
            else: code = "Я"; c_work += 1
                
            print_html += f"<td{bg_class}>{code}</td>"
            
        print_html += f"<td class='bold-text'>{c_work}</td><td class='bold-text'>{c_off}</td><td class='bold-text'>{c_abs}</td><td class='bold-text'>{c_rep}</td></tr>"
    print_html += "</table>"

    # Таблица замен остается без изменений внизу страницы
    print_html += f"<h3>📋 Сведения о привлеченных сотрудниках на замены:</h3>"
    print_html += "<table style='width: 60%; margin: 0 auto;'><tr style='background:#f2f4f4;'><th>Дата смены</th><th>ФИО Сотрудника</th><th>Из какого филиала</th></tr>"
    if replacements_history:
        for r_date, r_name, from_shop_id in replacements_history:
            try: formatted_date = datetime.datetime.strptime(r_date, "%Y-%m-%d").strftime("%d.%m.%Y")
            except: formatted_date = r_date
            print_html += f"<tr><td>{formatted_date}</td><td style='text-align:left; padding-left:10px;'>{r_name}</td><td>Магазин №{from_shop_id}</td></tr>"
    else:
        print_html += "<tr><td colspan='3' style='font-style:italic;'>В выбранном месяце сотрудники со стороны не привлекались</td></tr>"
    print_html += "</table></body></html>"
    
    return HTMLResponse(content=print_html)

if __name__ == "__main__":
    uvicorn.run("main:app", host="0.0.0.0", port=8000, reload=True)
