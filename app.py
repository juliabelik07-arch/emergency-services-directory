from datetime import datetime
from contextlib import contextmanager
import os
import re
import sqlite3
from functools import wraps
from io import BytesIO

from flask import (
    Flask, render_template, request, redirect, url_for, session,
    flash, abort, send_file
)
from werkzeug.security import generate_password_hash, check_password_hash
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "change-this-secret-key-for-real-use")
DB_PATH = os.path.join(os.path.dirname(__file__), "emergency_services.db")

CATEGORIES = [
    ("Пожарная безопасность", "Пожарная охрана и спасательные подразделения"),
    ("Медицина", "Скорая медицинская помощь и медицинские учреждения"),
    ("Правопорядок", "Полиция и службы охраны правопорядка"),
    ("Аварийные службы", "Газовая, электрическая и коммунальная аварийные службы"),
    ("Прочее", "Другие важные контактные службы"),
]

@contextmanager
def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

def init_db():
    with get_db() as db:
        db.executescript("""
        CREATE TABLE IF NOT EXISTS categories (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL UNIQUE,
            description TEXT
        );
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            full_name TEXT NOT NULL,
            username TEXT NOT NULL UNIQUE,
            password_hash TEXT NOT NULL,
            role TEXT NOT NULL DEFAULT 'user'
        );
        CREATE TABLE IF NOT EXISTS services (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            category_id INTEGER NOT NULL,
            name TEXT NOT NULL,
            phone TEXT NOT NULL UNIQUE,
            address TEXT,
            notes TEXT,
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL,
            FOREIGN KEY(category_id) REFERENCES categories(id)
        );
        CREATE TABLE IF NOT EXISTS user_services (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            service_id INTEGER NOT NULL,
            UNIQUE(user_id, service_id),
            FOREIGN KEY(user_id) REFERENCES users(id) ON DELETE CASCADE,
            FOREIGN KEY(service_id) REFERENCES services(id) ON DELETE CASCADE
        );
        CREATE TABLE IF NOT EXISTS change_log (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER,
            service_id INTEGER,
            operation TEXT NOT NULL,
            details TEXT,
            created_at TEXT NOT NULL,
            FOREIGN KEY(user_id) REFERENCES users(id),
            FOREIGN KEY(service_id) REFERENCES services(id) ON DELETE SET NULL
        );
        """)

        db.executemany(
            "INSERT OR IGNORE INTO categories(name, description) VALUES (?, ?)",
            CATEGORIES
        )
        categories = {row["name"]: row["id"] for row in
                      db.execute("SELECT id, name FROM categories")}

        # Демонстрационные учётные записи: Фамилия Имя Отчество
        demo_users = [
            ("Системный Администратор", "admin", "admin123", "admin"),
            ("Петров Иван Михайлович", "operator", "operator123", "user"),
            ("Смирнова Анна Викторовна", "manager", "manager123", "user"),
            ("Иванова Мария Дмитриевна", "specialist", "specialist123", "user"),
            ("Соколов Алексей Андреевич", "alex", "alex12345", "user"),
            ("Кузнецова Елена Александровна", "elena", "elena12345", "user"),
            ("Волков Дмитрий Сергеевич", "dmitry", "dmitry123", "user"),
            ("Морозова Ольга Игоревна", "olga", "olga12345", "user"),
            ("Новиков Сергей Владимирович", "sergey", "sergey123", "user"),
            ("Фёдорова Наталья Павловна", "natalia", "natalia12345", "user"),
        ]
        for full_name, username, password, role in demo_users:
            exists = db.execute("SELECT id FROM users WHERE username=?", (username,)).fetchone()
            if exists:
                db.execute("UPDATE users SET full_name=?, role=? WHERE username=?",
                           (full_name, role, username))
            else:
                db.execute("INSERT INTO users(full_name, username, password_hash, role) VALUES (?, ?, ?, ?)",
                           (full_name, username, generate_password_hash(password), role))

        now = datetime.now().strftime("%Y-%m-%d %H:%M")
        demo_services = [
            ("Пожарная безопасность", "Пожарная охрана", "101", "Единый номер экстренной службы", "Экстренный номер"),
            ("Пожарная безопасность", "Пожарно-спасательный отряд № 1", "+7 495 000-10-01", "Демонстрационный адрес № 1", "Учебная запись"),
            ("Пожарная безопасность", "Пожарно-спасательный отряд № 2", "+7 495 000-10-02", "Демонстрационный адрес № 2", "Учебная запись"),
            ("Пожарная безопасность", "Служба пожарной профилактики", "+7 495 000-10-03", "Демонстрационный адрес № 3", "Учебная запись"),
            ("Правопорядок", "Полиция", "102", "Единый номер экстренной службы", "Экстренный номер"),
            ("Правопорядок", "Дежурная часть № 1", "+7 495 000-20-01", "Демонстрационный адрес № 4", "Учебная запись"),
            ("Правопорядок", "Дежурная часть № 2", "+7 495 000-20-02", "Демонстрационный адрес № 5", "Учебная запись"),
            ("Правопорядок", "Служба охраны общественного порядка", "+7 495 000-20-03", "Демонстрационный адрес № 6", "Учебная запись"),
            ("Медицина", "Скорая медицинская помощь", "103", "Единый номер экстренной службы", "Экстренный номер"),
            ("Медицина", "Городская больница № 1", "+7 495 000-30-01", "Демонстрационный адрес № 7", "Учебная запись"),
            ("Медицина", "Городская больница № 2", "+7 495 000-30-02", "Демонстрационный адрес № 8", "Учебная запись"),
            ("Медицина", "Травматологический пункт", "+7 495 000-30-03", "Демонстрационный адрес № 9", "Учебная запись"),
            ("Медицина", "Детская медицинская помощь", "+7 495 000-30-04", "Демонстрационный адрес № 10", "Учебная запись"),
            ("Медицина", "Станция переливания крови", "+7 495 000-30-05", "Демонстрационный адрес № 11", "Учебная запись"),
            ("Аварийные службы", "Аварийная газовая служба", "104", "Единый номер экстренной службы", "Экстренный номер"),
            ("Аварийные службы", "Аварийная электрослужба", "+7 495 000-40-01", "Демонстрационный адрес № 12", "Учебная запись"),
            ("Аварийные службы", "Аварийная водоканал-служба", "+7 495 000-40-02", "Демонстрационный адрес № 13", "Учебная запись"),
            ("Аварийные службы", "Служба теплоснабжения", "+7 495 000-40-03", "Демонстрационный адрес № 14", "Учебная запись"),
            ("Аварийные службы", "Аварийная коммунальная служба", "+7 495 000-40-04", "Демонстрационный адрес № 15", "Учебная запись"),
            ("Аварийные службы", "Служба ремонта лифтов", "+7 495 000-40-05", "Демонстрационный адрес № 16", "Учебная запись"),
            ("Аварийные службы", "Служба газового оборудования", "+7 495 000-40-06", "Демонстрационный адрес № 17", "Учебная запись"),
            ("Прочее", "Единый номер вызова экстренных служб", "112", "Единый номер экстренной службы", "Экстренный номер"),
            ("Прочее", "Служба психологической помощи", "+7 495 000-50-01", "Демонстрационный адрес № 18", "Учебная запись"),
            ("Прочее", "Служба социальной поддержки", "+7 495 000-50-02", "Демонстрационный адрес № 19", "Учебная запись"),
            ("Прочее", "Служба помощи населению", "+7 495 000-50-03", "Демонстрационный адрес № 20", "Учебная запись"),
        ]
        for category, name, phone, address, notes in demo_services:
            exists = db.execute("SELECT id FROM services WHERE phone=?", (phone,)).fetchone()
            if not exists:
                db.execute("""INSERT INTO services
                    (category_id, name, phone, address, notes, created_at, updated_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?)""",
                    (categories[category], name, phone, address, notes, now, now))

def current_user():
    if "user_id" not in session:
        return None
    with get_db() as db:
        return db.execute("SELECT id, full_name, username, role FROM users WHERE id=?",
                          (session["user_id"],)).fetchone()

@app.context_processor
def inject_user():
    return {"current_user": current_user()}

def login_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if "user_id" not in session:
            return redirect(url_for("login"))
        return view(*args, **kwargs)
    return wrapped

def admin_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        user = current_user()
        if not user:
            return redirect(url_for("login"))
        if user["role"] != "admin":
            abort(403)
        return view(*args, **kwargs)
    return wrapped

def log_change(db, service_id, operation, details=""):
    db.execute("""INSERT INTO change_log(user_id, service_id, operation, details, created_at)
                  VALUES (?, ?, ?, ?, ?)""",
               (session.get("user_id"), service_id, operation, details,
                datetime.now().strftime("%Y-%m-%d %H:%M")))

def valid_phone(phone):
    cleaned = re.sub(r"[\s()+-]", "", phone)
    return bool(re.fullmatch(r"\d{3,15}", cleaned))

@app.route("/")
def index():
    if "user_id" not in session:
        return redirect(url_for("login"))
    return redirect(url_for("dashboard"))

@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        with get_db() as db:
            user = db.execute("SELECT * FROM users WHERE username=?", (username,)).fetchone()
        if user and check_password_hash(user["password_hash"], password):
            session["user_id"] = user["id"]
            flash("Вы успешно вошли в систему.", "success")
            return redirect(url_for("dashboard"))
        flash("Неверный логин или пароль.", "error")
    return render_template("login.html")

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))

@app.route("/dashboard")
@login_required
def dashboard():
    with get_db() as db:
        total = db.execute("SELECT COUNT(*) FROM services").fetchone()[0]
        categories = db.execute("""
            SELECT c.name, COUNT(s.id) AS amount
            FROM categories c LEFT JOIN services s ON s.category_id=c.id
            GROUP BY c.id ORDER BY c.name
        """).fetchall()
        recent = db.execute("""
            SELECT s.id, s.name, s.phone, c.name AS category
            FROM services s JOIN categories c ON c.id=s.category_id
            ORDER BY s.updated_at DESC, s.id DESC LIMIT 5
        """).fetchall()
    return render_template("dashboard.html", total=total, categories=categories, recent=recent)

@app.route("/services")
@login_required
def services():
    q = request.args.get("q", "").strip()
    category_id = request.args.get("category", "").strip()
    sort = request.args.get("sort", "name")
    allowed_sort = {
        "name": "s.name COLLATE NOCASE",
        "category": "c.name COLLATE NOCASE, s.name COLLATE NOCASE",
        "phone": "s.phone"
    }
    order_by = allowed_sort.get(sort, allowed_sort["name"])
    sql = """SELECT s.*, c.name AS category FROM services s
             JOIN categories c ON c.id=s.category_id WHERE 1=1"""
    params = []
    if q:
        sql += " AND (s.name LIKE ? OR s.phone LIKE ?)"
        params.extend([f"%{q}%", f"%{q}%"])
    if category_id.isdigit():
        sql += " AND s.category_id=?"
        params.append(int(category_id))
    sql += f" ORDER BY {order_by}"
    with get_db() as db:
        rows = db.execute(sql, params).fetchall()
        categories = db.execute("SELECT * FROM categories ORDER BY name").fetchall()
    return render_template("services.html", services=rows, categories=categories,
                           q=q, selected_category=category_id, sort=sort)

def service_form_data():
    with get_db() as db:
        return db.execute("SELECT * FROM categories ORDER BY name").fetchall()

@app.route("/services/new", methods=["GET", "POST"])
@login_required
@admin_required
def service_new():
    if request.method == "POST":
        name = request.form.get("name", "").strip()
        category_id = request.form.get("category_id", "").strip()
        phone = request.form.get("phone", "").strip()
        address = request.form.get("address", "").strip()
        notes = request.form.get("notes", "").strip()
        if not name or not category_id or not phone:
            flash("Заполните название, категорию и телефон.", "error")
        elif not category_id.isdigit():
            flash("Выберите корректную категорию.", "error")
        elif not valid_phone(phone):
            flash("Телефон должен содержать от 3 до 15 цифр. Допускаются пробелы, +, скобки и дефисы.", "error")
        else:
            now = datetime.now().strftime("%Y-%m-%d %H:%M")
            try:
                with get_db() as db:
                    cur = db.execute("""INSERT INTO services
                        (category_id, name, phone, address, notes, created_at, updated_at)
                        VALUES (?, ?, ?, ?, ?, ?, ?)""",
                        (int(category_id), name, phone, address, notes, now, now))
                    log_change(db, cur.lastrowid, "Создание", f"Добавлена служба «{name}»")
                flash("Служба добавлена.", "success")
                return redirect(url_for("services"))
            except sqlite3.IntegrityError:
                flash("Такой номер телефона уже существует.", "error")
    return render_template("service_form.html", categories=service_form_data(),
                           service=None, page_title="Добавить службу")

@app.route("/services/<int:service_id>")
@login_required
def service_detail(service_id):
    with get_db() as db:
        service = db.execute("""SELECT s.*, c.name AS category FROM services s
                                JOIN categories c ON c.id=s.category_id WHERE s.id=?""",
                             (service_id,)).fetchone()
    if not service:
        abort(404)
    return render_template("service_detail.html", service=service)

@app.route("/services/<int:service_id>/edit", methods=["GET", "POST"])
@login_required
@admin_required
def service_edit(service_id):
    with get_db() as db:
        service = db.execute("SELECT * FROM services WHERE id=?", (service_id,)).fetchone()
    if not service:
        abort(404)
    if request.method == "POST":
        name = request.form.get("name", "").strip()
        category_id = request.form.get("category_id", "").strip()
        phone = request.form.get("phone", "").strip()
        address = request.form.get("address", "").strip()
        notes = request.form.get("notes", "").strip()
        if not name or not category_id or not phone:
            flash("Заполните название, категорию и телефон.", "error")
        elif not category_id.isdigit() or not valid_phone(phone):
            flash("Проверьте категорию и формат телефона.", "error")
        else:
            now = datetime.now().strftime("%Y-%m-%d %H:%M")
            try:
                with get_db() as db:
                    db.execute("""UPDATE services SET category_id=?, name=?, phone=?,
                                  address=?, notes=?, updated_at=? WHERE id=?""",
                               (int(category_id), name, phone, address, notes, now, service_id))
                    log_change(db, service_id, "Редактирование", f"Изменена служба «{name}»")
                flash("Изменения сохранены.", "success")
                return redirect(url_for("service_detail", service_id=service_id))
            except sqlite3.IntegrityError:
                flash("Такой номер телефона уже используется другой записью.", "error")
    return render_template("service_form.html", categories=service_form_data(),
                           service=service, page_title="Редактировать службу")

@app.route("/services/<int:service_id>/delete", methods=["POST"])
@login_required
@admin_required
def service_delete(service_id):
    with get_db() as db:
        service = db.execute("SELECT name FROM services WHERE id=?", (service_id,)).fetchone()
        if not service:
            abort(404)
        log_change(db, service_id, "Удаление", f"Удалена служба «{service['name']}»")
        db.execute("DELETE FROM services WHERE id=?", (service_id,))
    flash("Запись удалена.", "success")
    return redirect(url_for("services"))

@app.route("/reports")
@login_required
def reports():
    with get_db() as db:
        rows = db.execute("""
            SELECT c.name AS category, COUNT(s.id) AS amount
            FROM categories c LEFT JOIN services s ON s.category_id=c.id
            GROUP BY c.id ORDER BY c.name
        """).fetchall()
        total = sum(row["amount"] for row in rows)
    return render_template("reports.html", rows=rows, total=total)

@app.route("/reports/export")
@login_required
def export_report():
    with get_db() as db:
        rows = db.execute("""
            SELECT c.name AS category, COUNT(s.id) AS amount
            FROM categories c LEFT JOIN services s ON s.category_id=c.id
            GROUP BY c.id ORDER BY c.name
        """).fetchall()
        total = sum(row["amount"] for row in rows)
    wb = Workbook()
    ws = wb.active
    ws.title = "Отчёт по категориям"
    ws.append(["Категория", "Количество служб"])
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="17324D")
        cell.alignment = Alignment(horizontal="center")
    for row in rows:
        ws.append([row["category"], row["amount"]])
    ws.append(["Всего", total])
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 22
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    return send_file(output, as_attachment=True, download_name="emergency_services_report.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/history")
@login_required
def history():
    with get_db() as db:
        rows = db.execute("""
            SELECT l.*, u.full_name, s.name AS service_name
            FROM change_log l
            LEFT JOIN users u ON u.id=l.user_id
            LEFT JOIN services s ON s.id=l.service_id
            ORDER BY l.id DESC LIMIT 100
        """).fetchall()
    return render_template("history.html", entries=rows)

@app.route("/users", methods=["GET", "POST"])
@login_required
@admin_required
def users():
    if request.method == "POST":
        full_name = request.form.get("full_name", "").strip()
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        role = request.form.get("role", "user")
        if not full_name or not username or len(password) < 6:
            flash("Заполните ФИО и логин; пароль должен быть не короче 6 символов.", "error")
        elif role not in ("admin", "user"):
            flash("Выбрана некорректная роль.", "error")
        else:
            try:
                with get_db() as db:
                    db.execute("""INSERT INTO users(full_name, username, password_hash, role)
                                  VALUES (?, ?, ?, ?)""",
                               (full_name, username, generate_password_hash(password), role))
                flash("Пользователь создан.", "success")
                return redirect(url_for("users"))
            except sqlite3.IntegrityError:
                flash("Пользователь с таким логином уже существует.", "error")
    with get_db() as db:
        rows = db.execute("SELECT id, full_name, username, role FROM users ORDER BY full_name").fetchall()
    return render_template("users.html", users=rows)

@app.errorhandler(403)
def forbidden(_):
    return render_template("message.html", title="Недостаточно прав",
                           message="Эта операция доступна только администратору."), 403

@app.errorhandler(404)
def not_found(_):
    return render_template("message.html", title="Страница не найдена",
                           message="Запрошенная запись или страница не существует."), 404

init_db()

if __name__ == "__main__":
    app.run(debug=True, host="127.0.0.1", port=5000)
