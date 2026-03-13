from __future__ import annotations

import base64
import io
import re
import sqlite3
import unicodedata
import uuid
from contextlib import closing
from datetime import date, datetime
from functools import wraps
from pathlib import Path

from openpyxl import Workbook
import qrcode
from PIL import Image
from flask import Flask, flash, g, redirect, render_template, request, send_file, session, url_for
from werkzeug.security import check_password_hash, generate_password_hash


BASE_DIR = Path(__file__).resolve().parent
DATABASE = BASE_DIR / "contractors.db"
STATIC_DIR = BASE_DIR / "static"
PHOTO_UPLOAD_DIR = STATIC_DIR / "uploads" / "contractors"
COURSE_UPLOAD_DIR = STATIC_DIR / "uploads" / "courses"
BRANDING_UPLOAD_DIR = STATIC_DIR / "uploads" / "branding"
ALLOWED_IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".webp"}
ALLOWED_DOCUMENT_EXTENSIONS = {".pdf", ".png", ".jpg", ".jpeg", ".webp"}
PERSONNEL_TYPES = ("Contratista", "Transportista", "Proveedor", "Visitante")
BLOCK_DURATION_OPTIONS = (
    ("3_months", "3 meses"),
    ("6_months", "6 meses"),
    ("1_year", "1 ano"),
    ("indefinite", "Indefinido"),
)
REPORT_TYPES = (
    ("contratistas", "Contratistas"),
    ("transportistas", "Transportistas"),
    ("visitantes", "Visitantes"),
    ("proveedores", "Proveedores"),
    ("amonestaciones", "Amonestaciones"),
)
USER_ROLES = (
    ("admin", "Administrador"),
    ("supervisor", "Supervisor"),
    ("capturista", "Capturista"),
)
DEFAULT_ADMIN_USERNAME = "Williams Quinteros"
DEFAULT_ADMIN_PASSWORD = "Admin12345!"

app = Flask(__name__)
app.config["SECRET_KEY"] = "dev-secret-key-change-me"


def ensure_upload_dirs() -> None:
    PHOTO_UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
    COURSE_UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
    BRANDING_UPLOAD_DIR.mkdir(parents=True, exist_ok=True)


def get_db() -> sqlite3.Connection:
    if "db" not in g:
        g.db = sqlite3.connect(DATABASE)
        g.db.row_factory = sqlite3.Row
    return g.db


@app.teardown_appcontext
def close_db(_: object | None) -> None:
    db = g.pop("db", None)
    if db is not None:
        db.close()


def init_db() -> None:
    ensure_upload_dirs()
    schema = """
    CREATE TABLE IF NOT EXISTS companies (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT NOT NULL,
        rfc TEXT NOT NULL UNIQUE,
        contact_name TEXT,
        contact_phone TEXT,
        created_at TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS contractors (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        full_name TEXT NOT NULL,
        personnel_type TEXT NOT NULL DEFAULT 'Contratista',
        curp TEXT,
        phone TEXT,
        photo_path TEXT,
        company TEXT NOT NULL,
        company_id INTEGER,
        badge_id TEXT NOT NULL UNIQUE,
        blocked_until TEXT,
        block_reason TEXT,
        block_comment TEXT,
        created_at TEXT NOT NULL,
        FOREIGN KEY (company_id) REFERENCES companies (id)
    );

    CREATE TABLE IF NOT EXISTS contractor_courses (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        contractor_id INTEGER NOT NULL,
        course_catalog_id INTEGER,
        course_name TEXT NOT NULL,
        taken_on TEXT NOT NULL,
        expires_on TEXT NOT NULL,
        document_path TEXT NOT NULL,
        created_at TEXT NOT NULL,
        FOREIGN KEY (contractor_id) REFERENCES contractors (id)
    );

    CREATE TABLE IF NOT EXISTS contractor_block_history (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        contractor_id INTEGER NOT NULL,
        blocked_on TEXT NOT NULL,
        blocked_until TEXT,
        duration_label TEXT NOT NULL,
        block_reason TEXT NOT NULL,
        block_comment TEXT,
        FOREIGN KEY (contractor_id) REFERENCES contractors (id)
    );

    CREATE TABLE IF NOT EXISTS contractor_warnings (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        contractor_id INTEGER NOT NULL,
        warning_date TEXT NOT NULL,
        warning_reason TEXT NOT NULL,
        warning_comment TEXT,
        created_by_user_id INTEGER,
        created_at TEXT NOT NULL,
        FOREIGN KEY (contractor_id) REFERENCES contractors (id),
        FOREIGN KEY (created_by_user_id) REFERENCES users (id)
    );

    CREATE TABLE IF NOT EXISTS course_catalog (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT NOT NULL UNIQUE,
        created_at TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS entries (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        contractor_id INTEGER NOT NULL,
        check_in TEXT NOT NULL,
        check_out TEXT,
        notes TEXT,
        FOREIGN KEY (contractor_id) REFERENCES contractors (id)
    );

    CREATE TABLE IF NOT EXISTS app_settings (
        setting_key TEXT PRIMARY KEY,
        setting_value TEXT
    );

    CREATE TABLE IF NOT EXISTS users (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        username TEXT NOT NULL UNIQUE,
        full_name TEXT NOT NULL,
        password_hash TEXT NOT NULL,
        role TEXT NOT NULL DEFAULT 'capturista',
        is_active INTEGER NOT NULL DEFAULT 1,
        created_at TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS audit_logs (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        user_id INTEGER,
        username TEXT NOT NULL,
        action_type TEXT NOT NULL,
        entity_type TEXT NOT NULL,
        entity_id INTEGER,
        details TEXT,
        created_at TEXT NOT NULL,
        FOREIGN KEY (user_id) REFERENCES users (id)
    );
    """
    with closing(sqlite3.connect(DATABASE)) as connection:
        connection.row_factory = sqlite3.Row
        connection.executescript(schema)
        contractor_columns = {
            row[1] for row in connection.execute("PRAGMA table_info(contractors)").fetchall()
        }
        if "company_id" not in contractor_columns:
            connection.execute("ALTER TABLE contractors ADD COLUMN company_id INTEGER")
        if "curp" not in contractor_columns:
            connection.execute("ALTER TABLE contractors ADD COLUMN curp TEXT")
        if "personnel_type" not in contractor_columns:
            connection.execute("ALTER TABLE contractors ADD COLUMN personnel_type TEXT NOT NULL DEFAULT 'Contratista'")
        if "phone" not in contractor_columns:
            connection.execute("ALTER TABLE contractors ADD COLUMN phone TEXT")
        if "photo_path" not in contractor_columns:
            connection.execute("ALTER TABLE contractors ADD COLUMN photo_path TEXT")
        if "blocked_until" not in contractor_columns:
            connection.execute("ALTER TABLE contractors ADD COLUMN blocked_until TEXT")
        if "block_reason" not in contractor_columns:
            connection.execute("ALTER TABLE contractors ADD COLUMN block_reason TEXT")
        if "block_comment" not in contractor_columns:
            connection.execute("ALTER TABLE contractors ADD COLUMN block_comment TEXT")
        course_columns = {
            row[1] for row in connection.execute("PRAGMA table_info(contractor_courses)").fetchall()
        }
        if "course_catalog_id" not in course_columns:
            connection.execute("ALTER TABLE contractor_courses ADD COLUMN course_catalog_id INTEGER")
        warning_columns = {
            row[1] for row in connection.execute("PRAGMA table_info(contractor_warnings)").fetchall()
        }
        if "created_by_user_id" not in warning_columns:
            connection.execute("ALTER TABLE contractor_warnings ADD COLUMN created_by_user_id INTEGER")
        migrate_companies(connection)
        seed_default_admin(connection)
        connection.commit()


def migrate_companies(connection: sqlite3.Connection) -> None:
    existing = connection.execute(
        "SELECT id, company FROM contractors WHERE company_id IS NULL OR company_id = ''"
    ).fetchall()
    if not existing:
        return

    company_map: dict[str, int] = {
        row["name"]: row["id"]
        for row in connection.execute("SELECT id, name FROM companies").fetchall()
    }

    for index, row in enumerate(existing, start=1):
        company_name = row["company"].strip()
        if not company_name:
            continue
        company_id = company_map.get(company_name)
        if company_id is None:
            legacy_rfc = f"LEGACY-{index:06d}"
            existing_company = connection.execute(
                """
                SELECT id
                FROM companies
                WHERE name = ? OR rfc = ?
                LIMIT 1
                """,
                (company_name, legacy_rfc),
            ).fetchone()
            if existing_company is not None:
                company_id = existing_company["id"]
                company_map[company_name] = company_id
            else:
                cursor = connection.execute(
                    """
                    INSERT INTO companies (name, rfc, contact_name, contact_phone, created_at)
                    VALUES (?, ?, ?, ?, ?)
                    """,
                    (
                        company_name,
                        legacy_rfc,
                        "",
                        "",
                        datetime.now().isoformat(timespec="seconds"),
                    ),
                )
                company_id = cursor.lastrowid
                company_map[company_name] = company_id

        connection.execute(
            "UPDATE contractors SET company_id = ? WHERE id = ?",
            (company_id, row["id"]),
        )


def normalize_user_role(raw_value: str) -> str:
    value = (raw_value or "").strip().lower()
    allowed = {item[0] for item in USER_ROLES}
    if value not in allowed:
        return "capturista"
    return value


def seed_default_admin(connection: sqlite3.Connection) -> None:
    existing_admin = connection.execute("SELECT id FROM users LIMIT 1").fetchone()
    if existing_admin is not None:
        return
    connection.execute(
        """
        INSERT INTO users (username, full_name, password_hash, role, is_active, created_at)
        VALUES (?, ?, ?, ?, ?, ?)
        """,
        (
            DEFAULT_ADMIN_USERNAME,
            DEFAULT_ADMIN_USERNAME,
            generate_password_hash(DEFAULT_ADMIN_PASSWORD),
            "admin",
            1,
            datetime.now().isoformat(timespec="seconds"),
        ),
    )


def query_all(sql: str, params: tuple = ()) -> list[sqlite3.Row]:
    return get_db().execute(sql, params).fetchall()


def query_one(sql: str, params: tuple = ()) -> sqlite3.Row | None:
    return get_db().execute(sql, params).fetchone()


def get_company_options() -> list[sqlite3.Row]:
    return query_all("SELECT id, name, rfc FROM companies ORDER BY name")


def get_course_catalog() -> list[sqlite3.Row]:
    return query_all("SELECT id, name FROM course_catalog ORDER BY name")


def get_setting(setting_key: str) -> str | None:
    setting = query_one(
        "SELECT setting_value FROM app_settings WHERE setting_key = ?",
        (setting_key,),
    )
    if setting is None:
        return None
    return setting["setting_value"]


def set_setting(setting_key: str, setting_value: str | None) -> None:
    get_db().execute(
        """
        INSERT INTO app_settings (setting_key, setting_value)
        VALUES (?, ?)
        ON CONFLICT(setting_key) DO UPDATE SET setting_value = excluded.setting_value
        """,
        (setting_key, setting_value),
    )


def get_user_by_id(user_id: int | None) -> sqlite3.Row | None:
    if not user_id:
        return None
    return query_one(
        """
        SELECT id, username, full_name, role, is_active, created_at
        FROM users
        WHERE id = ?
        """,
        (user_id,),
    )


def get_current_user() -> sqlite3.Row | None:
    if hasattr(g, "current_user"):
        return g.current_user
    user_id = session.get("user_id")
    g.current_user = get_user_by_id(user_id)
    return g.current_user


def user_has_role(*roles: str) -> bool:
    current_user = get_current_user()
    return current_user is not None and current_user["role"] in roles


def log_audit(action_type: str, entity_type: str, entity_id: int | None = None, details: str | None = None) -> None:
    current_user = get_current_user()
    username = current_user["username"] if current_user is not None else "Sistema"
    user_id = current_user["id"] if current_user is not None else None
    get_db().execute(
        """
        INSERT INTO audit_logs (user_id, username, action_type, entity_type, entity_id, details, created_at)
        VALUES (?, ?, ?, ?, ?, ?, ?)
        """,
        (
            user_id,
            username,
            action_type,
            entity_type,
            entity_id,
            details or "",
            datetime.now().isoformat(timespec="seconds"),
        ),
    )


def role_required(*roles: str):
    def decorator(view_function):
        @wraps(view_function)
        def wrapped_view(*args, **kwargs):
            current_user = get_current_user()
            if current_user is None:
                return redirect(url_for("login", next=request.path))
            if current_user["role"] not in roles:
                flash("No tienes permisos para realizar esta accion.", "error")
                return redirect(url_for("index"))
            return view_function(*args, **kwargs)

        return wrapped_view

    return decorator


def get_logo_branding() -> dict[str, str | int | None]:
    logo_path = get_setting("logo_path")
    logo_version = None
    if logo_path:
        logo_file = STATIC_DIR / logo_path
        if logo_file.exists():
            logo_version = int(logo_file.stat().st_mtime)
        else:
            logo_path = None
    return {
        "logo_path": logo_path,
        "logo_version": logo_version,
    }


def normalize_personnel_type(raw_value: str) -> str:
    value = (raw_value or "").strip().title()
    if value not in PERSONNEL_TYPES:
        return "Contratista"
    return value


def add_months(base_date: date, months: int) -> date:
    month_index = base_date.month - 1 + months
    year = base_date.year + month_index // 12
    month = month_index % 12 + 1
    month_lengths = [31, 29 if year % 4 == 0 and (year % 100 != 0 or year % 400 == 0) else 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31]
    day = min(base_date.day, month_lengths[month - 1])
    return date(year, month, day)


def calculate_block_until(duration_key: str) -> date | None:
    today = date.today()
    if duration_key == "3_months":
        return add_months(today, 3)
    if duration_key == "6_months":
        return add_months(today, 6)
    if duration_key == "1_year":
        return add_months(today, 12)
    if duration_key == "indefinite":
        return None
    return None


def get_block_duration_label(duration_key: str) -> str:
    for option_value, option_label in BLOCK_DURATION_OPTIONS:
        if option_value == duration_key:
            return option_label
    return duration_key


def build_reports_dataset(report_type: str, date_from: str, date_to: str) -> tuple[list[str], list[sqlite3.Row], str]:
    clauses: list[str] = []
    params: list[str] = []

    if report_type == "amonestaciones":
        sql = """
            SELECT contractor_warnings.warning_date,
                   contractors.full_name,
                   contractors.personnel_type,
                   COALESCE(companies.name, contractors.company, 'Visitante') AS company,
                   contractors.badge_id,
                   contractor_warnings.warning_reason,
                   COALESCE(contractor_warnings.warning_comment, '-') AS warning_comment,
                   COALESCE(users.full_name, users.username, 'Sistema') AS created_by
            FROM contractor_warnings
            JOIN contractors ON contractors.id = contractor_warnings.contractor_id
            LEFT JOIN companies ON companies.id = contractors.company_id
            LEFT JOIN users ON users.id = contractor_warnings.created_by_user_id
        """
        if date_from:
            clauses.append("date(contractor_warnings.warning_date) >= date(?)")
            params.append(date_from)
        if date_to:
            clauses.append("date(contractor_warnings.warning_date) <= date(?)")
            params.append(date_to)
        if clauses:
            sql += " WHERE " + " AND ".join(clauses)
        sql += " ORDER BY contractor_warnings.id DESC"
        headers = ["Fecha amonestacion", "Nombre", "Tipo", "Empresa", "Gafete", "Motivo", "Comentario", "Capturo"]
        return headers, query_all(sql, tuple(params)), "Historial de amonestaciones"

    personnel_type_map = {
        "contratistas": "Contratista",
        "transportistas": "Transportista",
        "visitantes": "Visitante",
        "proveedores": "Proveedor",
    }
    personnel_type = personnel_type_map.get(report_type, "Visitante")
    sql = """
        SELECT entries.check_in,
               COALESCE(entries.check_out, 'Pendiente') AS check_out,
               contractors.full_name,
               contractors.personnel_type,
               COALESCE(companies.name, contractors.company, 'Visitante') AS company,
               contractors.phone,
               contractors.badge_id,
               entries.notes
        FROM entries
        JOIN contractors ON contractors.id = entries.contractor_id
        LEFT JOIN companies ON companies.id = contractors.company_id
        WHERE contractors.personnel_type = ?
    """
    params.append(personnel_type)
    if date_from:
        clauses.append("date(entries.check_in) >= date(?)")
        params.append(date_from)
    if date_to:
        clauses.append("date(entries.check_in) <= date(?)")
        params.append(date_to)
    if clauses:
        sql += " AND " + " AND ".join(clauses)
    sql += " ORDER BY entries.id DESC"
    headers = ["Entrada", "Salida", "Nombre", "Tipo", "Empresa", "Celular", "Gafete", "Motivo de visita"]
    title_map = {
        "Contratista": "Registros de contratistas",
        "Transportista": "Registros de transportistas",
        "Visitante": "Registros de visitantes",
        "Proveedor": "Registros de proveedores",
    }
    title = title_map.get(personnel_type, "Registros")
    return headers, query_all(sql, tuple(params)), title


def build_excel_file(sheet_title: str, headers: list[str], rows: list[sqlite3.Row]) -> io.BytesIO:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = sheet_title[:31]
    sheet.append(headers)
    for row in rows:
        sheet.append(list(row))

    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)
    return output


def enrich_block_status(row: sqlite3.Row | dict[str, object] | None) -> dict[str, object] | None:
    if row is None:
        return None
    item = dict(row)
    blocked_until = item.get("blocked_until")
    is_blocked = False
    if blocked_until:
        try:
            is_blocked = date.fromisoformat(str(blocked_until)) >= date.today()
        except ValueError:
            is_blocked = False
    elif item.get("block_reason"):
        is_blocked = True
    item["is_blocked"] = is_blocked
    return item


@app.before_request
def require_login() -> None:
    public_endpoints = {"login", "static"}
    if request.endpoint in public_endpoints or request.endpoint is None:
        return
    current_user = get_current_user()
    if current_user is None:
        session.clear()
        return redirect(url_for("login", next=request.path))
    if not current_user["is_active"] and request.endpoint != "logout":
        session.clear()
        flash("Tu usuario esta inactivo. Contacta al administrador.", "error")
        return redirect(url_for("login"))


@app.context_processor
def inject_branding() -> dict[str, dict[str, str | int | None]]:
    return {
        "branding": get_logo_branding(),
        "personnel_types": PERSONNEL_TYPES,
        "block_duration_options": BLOCK_DURATION_OPTIONS,
        "today_iso": date.today().isoformat(),
        "current_user": get_current_user(),
        "user_roles": USER_ROLES,
    }

def build_company_prefix(company: str) -> str:
    normalized = unicodedata.normalize("NFKD", company)
    ascii_company = normalized.encode("ascii", "ignore").decode("ascii").upper()
    cleaned = re.sub(r"[^A-Z0-9]+", "-", ascii_company).strip("-")
    prefix = cleaned[:10]
    return prefix or "EMPRESA"


def generate_badge_id(company: str) -> str:
    prefix = build_company_prefix(company)
    latest = query_one(
        """
        SELECT badge_id
        FROM contractors
        WHERE badge_id LIKE ?
        ORDER BY id DESC
        LIMIT 1
        """,
        (f"{prefix}-%",),
    )
    next_number = 1
    if latest is not None:
        match = re.search(r"-(\d+)$", latest["badge_id"])
        if match:
            next_number = int(match.group(1)) + 1
    return f"{prefix}-{next_number:04d}"


def resolve_personnel_company(personnel_type: str, company_id: str) -> tuple[str, int | None] | None:
    if personnel_type == "Visitante":
        return ("Visitante", None)

    if not company_id:
        return None

    company = query_one("SELECT id, name FROM companies WHERE id = ?", (company_id,))
    if company is None:
        return None
    return (company["name"], company["id"])


def find_curp_registration(curp: str, exclude_contractor_id: int | None = None) -> sqlite3.Row | None:
    curp = curp.strip().upper()
    sql = """
        SELECT contractors.id, contractors.full_name,
               COALESCE(companies.name, contractors.company, 'Visitante') AS company
        FROM contractors
        LEFT JOIN companies ON companies.id = contractors.company_id
        WHERE contractors.curp = ?
    """
    params: list[object] = [curp]
    if exclude_contractor_id is not None:
        sql += " AND contractors.id != ?"
        params.append(exclude_contractor_id)
    return query_one(sql, tuple(params))


def save_upload(file_storage, target_dir: Path, allowed_extensions: set[str], current_relative_path: str | None = None) -> str | None:
    if file_storage is None or not file_storage.filename:
        return current_relative_path

    suffix = Path(file_storage.filename).suffix.lower()
    if suffix not in allowed_extensions:
        raise ValueError("Tipo de archivo no permitido.")

    target_dir.mkdir(parents=True, exist_ok=True)
    if current_relative_path:
        current_path = STATIC_DIR / current_relative_path
        if current_path.exists():
            current_path.unlink()

    filename = f"{uuid.uuid4().hex}{suffix}"
    destination = target_dir / filename
    file_storage.save(destination)
    return str(destination.relative_to(STATIC_DIR)).replace("\\", "/")


def save_camera_photo(data_url: str | None, target_dir: Path, current_relative_path: str | None = None) -> str | None:
    if not data_url:
        return current_relative_path

    header, _, payload = data_url.partition(",")
    if not payload or "image/" not in header:
        raise ValueError("Formato de imagen no valido.")

    match = re.match(r"data:image/(?P<ext>[a-zA-Z0-9+]+);base64$", header)
    if not match:
        raise ValueError("Formato de imagen no valido.")

    extension_map = {
        "jpeg": ".jpg",
        "jpg": ".jpg",
        "png": ".png",
        "webp": ".webp",
    }
    suffix = extension_map.get(match.group("ext").lower())
    if suffix not in ALLOWED_IMAGE_EXTENSIONS:
        raise ValueError("Tipo de imagen no permitido.")

    try:
        binary = base64.b64decode(payload)
    except ValueError as exc:
        raise ValueError("No se pudo procesar la imagen capturada.") from exc

    target_dir.mkdir(parents=True, exist_ok=True)
    if current_relative_path:
        current_path = STATIC_DIR / current_relative_path
        if current_path.exists():
            current_path.unlink()

    filename = f"{uuid.uuid4().hex}{suffix}"
    destination = target_dir / filename
    image = Image.open(io.BytesIO(binary))
    image = image.convert("RGB") if suffix in {".jpg", ".png"} else image
    if suffix == ".jpg":
        image.save(destination, format="JPEG", quality=92)
    elif suffix == ".png":
        image.save(destination, format="PNG")
    elif suffix == ".webp":
        image.save(destination, format="WEBP", quality=92)
    else:
        raise ValueError("Tipo de imagen no permitido.")
    return str(destination.relative_to(STATIC_DIR)).replace("\\", "/")


def delete_static_file(relative_path: str | None) -> None:
    if not relative_path:
        return
    file_path = STATIC_DIR / relative_path
    if file_path.exists():
        file_path.unlink()


def add_one_year(taken_on: date) -> date:
    try:
        return taken_on.replace(year=taken_on.year + 1)
    except ValueError:
        return taken_on.replace(year=taken_on.year + 1, day=28)


def build_course_payload(course_name: str, taken_on_value: str, document_relative_path: str) -> dict[str, str]:
    taken_on = date.fromisoformat(taken_on_value)
    if taken_on > date.today():
        raise ValueError("La fecha del curso no puede estar en el futuro.")
    expires_on = add_one_year(taken_on)
    return {
        "course_name": course_name.strip(),
        "taken_on": taken_on.isoformat(),
        "expires_on": expires_on.isoformat(),
        "document_path": document_relative_path,
    }


def extract_scan_identifier(scan_value: str) -> str:
    normalized = (scan_value or "").strip()
    if not normalized:
        return ""

    upper_value = normalized.upper()
    match = re.search(r"CURP:\s*([A-Z0-9]{18})", upper_value)
    if match:
        return match.group(1).strip()

    match = re.search(r"GAFETE:\s*([A-Z0-9-]+)", upper_value)
    if match:
        return match.group(1).strip()

    compact = upper_value.replace("\r", "\n")
    first_token = compact.splitlines()[0].strip() if compact.splitlines() else compact
    curp_match = re.fullmatch(r"[A-Z]{4}\d{6}[A-Z]{6}[A-Z0-9]{2}", first_token)
    if curp_match:
        return first_token

    simple_match = re.fullmatch(r"[A-Z0-9]+-\d{4,}", first_token)
    if simple_match:
        return first_token

    return upper_value


def get_contractor_courses(contractor_id: int) -> list[dict[str, object]]:
    rows = query_all(
        """
        SELECT id, course_name, taken_on, expires_on, document_path, created_at
        FROM contractor_courses
        WHERE contractor_id = ?
        ORDER BY expires_on DESC, course_name
        """,
        (contractor_id,),
    )
    today = date.today()
    courses: list[dict[str, object]] = []
    for row in rows:
        expires_on = date.fromisoformat(row["expires_on"])
        courses.append(
            {
                "id": row["id"],
                "course_name": row["course_name"],
                "taken_on": row["taken_on"],
                "expires_on": row["expires_on"],
                "document_path": row["document_path"],
                "is_current": expires_on >= today,
                "status_label": "Vigente" if expires_on >= today else "Vencido",
            }
        )
    return courses


def get_badge_status(courses: list[dict[str, object]]) -> tuple[str, str]:
    if not courses:
        return "Sin cursos", "warning"
    if all(bool(course["is_current"]) for course in courses):
        return "Vigente", "success"
    return "Vencido", "error"


def build_qr_code(contractor: sqlite3.Row, courses: list[dict[str, object]], badge_status: str) -> str:
    payload = (contractor["curp"] or contractor["badge_id"] or "").strip().upper()
    qr = qrcode.QRCode(box_size=10, border=4)
    qr.add_data(payload)
    qr.make(fit=True)

    image = qr.make_image(fill_color="black", back_color="white")
    buffer = io.BytesIO()
    image.save(buffer, format="PNG")
    encoded = base64.b64encode(buffer.getvalue()).decode("ascii")
    return f"data:image/png;base64,{encoded}"


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        next_url = request.form.get("next", "").strip()

        user = query_one(
            """
            SELECT id, username, full_name, password_hash, role, is_active
            FROM users
            WHERE username = ?
            """,
            (username,),
        )
        if user is None or not check_password_hash(user["password_hash"], password):
            flash("Usuario o contrasena incorrectos.", "error")
            return redirect(url_for("login", next=next_url))
        if not user["is_active"]:
            flash("Tu usuario esta inactivo. Contacta al administrador.", "error")
            return redirect(url_for("login"))

        session.clear()
        session["user_id"] = user["id"]
        log_audit("login", "sesion", user["id"], "Inicio de sesion")
        get_db().commit()
        flash(f"Bienvenido, {user['full_name']}.", "success")
        if next_url and next_url.startswith("/"):
            return redirect(next_url)
        return redirect(url_for("index"))

    if get_current_user() is not None:
        return redirect(url_for("index"))
    return render_template("login.html", next_url=request.args.get("next", ""))


@app.get("/logout")
def logout():
    current_user = get_current_user()
    if current_user is not None:
        log_audit("logout", "sesion", current_user["id"], "Cierre de sesion")
        get_db().commit()
    session.clear()
    flash("Sesion cerrada correctamente.", "success")
    return redirect(url_for("login"))


@app.route("/users", methods=["GET", "POST"])
@role_required("admin")
def users():
    db = get_db()
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        full_name = request.form.get("full_name", "").strip()
        password = request.form.get("password", "")
        role = normalize_user_role(request.form.get("role", "capturista"))

        if not username or not full_name or not password:
            flash("Captura usuario, nombre completo y contrasena.", "error")
            return redirect(url_for("users"))

        try:
            cursor = db.execute(
                """
                INSERT INTO users (username, full_name, password_hash, role, is_active, created_at)
                VALUES (?, ?, ?, ?, ?, ?)
                """,
                (
                    username,
                    full_name,
                    generate_password_hash(password),
                    role,
                    1,
                    datetime.now().isoformat(timespec="seconds"),
                ),
            )
            log_audit("create", "usuario", cursor.lastrowid, f"Alta de usuario {username} con rol {role}")
            db.commit()
            flash("Usuario creado correctamente.", "success")
        except sqlite3.IntegrityError:
            flash("Ya existe un usuario con ese nombre.", "error")
        return redirect(url_for("users"))

    user_rows = query_all(
        """
        SELECT id, username, full_name, role, is_active, created_at
        FROM users
        ORDER BY full_name, username
        """
    )
    return render_template("users.html", users=user_rows)


@app.route("/users/<int:user_id>/edit", methods=["GET", "POST"])
@role_required("admin")
def edit_user(user_id: int):
    db = get_db()
    user = query_one(
        """
        SELECT id, username, full_name, role, is_active, created_at
        FROM users
        WHERE id = ?
        """,
        (user_id,),
    )
    if user is None:
        flash("No se encontro el usuario solicitado.", "error")
        return redirect(url_for("users"))

    if request.method == "POST":
        full_name = request.form.get("full_name", "").strip()
        role = normalize_user_role(request.form.get("role", "capturista"))
        password = request.form.get("password", "")
        is_active = 1 if request.form.get("is_active") == "1" else 0

        if not full_name:
            flash("Captura el nombre completo del usuario.", "error")
            return redirect(url_for("edit_user", user_id=user_id))

        if password:
            db.execute(
                """
                UPDATE users
                SET full_name = ?, role = ?, password_hash = ?, is_active = ?
                WHERE id = ?
                """,
                (full_name, role, generate_password_hash(password), is_active, user_id),
            )
        else:
            db.execute(
                """
                UPDATE users
                SET full_name = ?, role = ?, is_active = ?
                WHERE id = ?
                """,
                (full_name, role, is_active, user_id),
            )
        log_audit("update", "usuario", user_id, f"Actualizacion de usuario {user['username']}")
        db.commit()
        flash("Usuario actualizado correctamente.", "success")
        return redirect(url_for("users"))

    return render_template("edit_user.html", user=user)


@app.get("/audit-logs")
@role_required("admin", "supervisor")
def audit_logs():
    rows = query_all(
        """
        SELECT id, username, action_type, entity_type, entity_id, details, created_at
        FROM audit_logs
        ORDER BY id DESC
        LIMIT 300
        """
    )
    return render_template("audit_logs.html", audit_logs=rows)


@app.route("/")
def index():
    selected_company = request.args.get("company_id", "").strip()
    search_term = request.args.get("q", "").strip()
    selected_active_type = request.args.get("active_type", "").strip()
    companies = get_company_options()

    params: list[str] = []
    filters: list[str] = []
    if selected_company:
        filters.append("companies.id = ?")
        params.append(selected_company)
    if search_term:
        filters.append(
            """
            (
                contractors.full_name LIKE ?
                OR contractors.badge_id LIKE ?
                OR companies.name LIKE ?
            )
            """
        )
        like_term = f"%{search_term}%"
        params.extend([like_term, like_term, like_term])
    if selected_active_type and selected_active_type in PERSONNEL_TYPES:
        filters.append("contractors.personnel_type = ?")
        params.append(selected_active_type)

    where_clause = " AND ".join(filters)
    if where_clause:
        where_clause = " AND " + where_clause

    active_entries = query_all(
        f"""
        SELECT entries.id, contractors.full_name, contractors.personnel_type, contractors.phone,
               COALESCE(companies.name, contractors.company, 'Visitante') AS company,
               contractors.badge_id, entries.check_in, entries.notes
        FROM entries
        JOIN contractors ON contractors.id = entries.contractor_id
        LEFT JOIN companies ON companies.id = contractors.company_id
        WHERE entries.check_out IS NULL{where_clause}
        ORDER BY entries.check_in DESC
        """,
        tuple(params),
    )
    recent_entries = query_all(
        f"""
        SELECT contractors.full_name, COALESCE(companies.name, contractors.company, 'Visitante') AS company,
               contractors.badge_id, entries.check_in, entries.check_out
        FROM entries
        JOIN contractors ON contractors.id = entries.contractor_id
        LEFT JOIN companies ON companies.id = contractors.company_id
        WHERE 1 = 1{where_clause}
        ORDER BY entries.id DESC
        LIMIT 10
        """,
        tuple(params),
    )
    manual_contractors = query_all(
        """
        SELECT contractors.id, contractors.full_name, contractors.personnel_type, contractors.badge_id,
               companies.id AS company_id, COALESCE(companies.name, contractors.company, 'Visitante') AS company
        FROM contractors
        LEFT JOIN companies ON companies.id = contractors.company_id
        ORDER BY contractors.full_name
        """
    )
    active_summary = {personnel_type: 0 for personnel_type in PERSONNEL_TYPES}
    for entry in active_entries:
        personnel_type = entry["personnel_type"] or "Contratista"
        if personnel_type in active_summary:
            active_summary[personnel_type] += 1
    total_contractors = query_one("SELECT COUNT(*) AS total FROM contractors")
    return render_template(
        "index.html",
        active_entries=active_entries,
        recent_entries=recent_entries,
        total_contractors=total_contractors["total"] if total_contractors else 0,
        active_summary=active_summary,
        companies=companies,
        manual_contractors=manual_contractors,
        selected_company=selected_company,
        selected_active_type=selected_active_type,
        search_term=search_term,
    )


@app.route("/settings/branding", methods=["GET", "POST"])
@role_required("admin")
def branding_settings():
    db = get_db()
    current_logo_path = get_setting("logo_path")

    if request.method == "POST":
        action = request.form.get("action", "save")
        if action == "delete":
            delete_static_file(current_logo_path)
            set_setting("logo_path", None)
            log_audit("delete", "logo", None, "Eliminacion del logo del sistema")
            db.commit()
            flash("Logo eliminado correctamente.", "success")
            return redirect(url_for("branding_settings"))

        try:
            logo_path = save_upload(
                request.files.get("logo"),
                BRANDING_UPLOAD_DIR,
                ALLOWED_IMAGE_EXTENSIONS,
                current_relative_path=current_logo_path,
            )
        except ValueError:
            flash("El logo debe ser PNG, JPG, JPEG o WEBP.", "error")
            return redirect(url_for("branding_settings"))

        if not logo_path:
            flash("Selecciona una imagen para guardar el logo.", "error")
            return redirect(url_for("branding_settings"))

        set_setting("logo_path", logo_path)
        log_audit("update", "logo", None, "Actualizacion del logo del sistema")
        db.commit()
        flash("Logo actualizado correctamente.", "success")
        return redirect(url_for("branding_settings"))

    return render_template("branding_settings.html")


@app.get("/reports")
def reports():
    report_type = request.args.get("report_type", "visitantes").strip().lower()
    if report_type not in {item[0] for item in REPORT_TYPES}:
        report_type = "visitantes"
    date_from = request.args.get("date_from", "").strip()
    date_to = request.args.get("date_to", "").strip()

    headers, rows, report_title = build_reports_dataset(report_type, date_from, date_to)
    return render_template(
        "reports.html",
        report_types=REPORT_TYPES,
        selected_report_type=report_type,
        date_from=date_from,
        date_to=date_to,
        headers=headers,
        rows=rows,
        report_title=report_title,
    )


@app.get("/reports/export")
def export_reports():
    report_type = request.args.get("report_type", "visitantes").strip().lower()
    if report_type not in {item[0] for item in REPORT_TYPES}:
        report_type = "visitantes"
    date_from = request.args.get("date_from", "").strip()
    date_to = request.args.get("date_to", "").strip()

    headers, rows, report_title = build_reports_dataset(report_type, date_from, date_to)
    excel_file = build_excel_file(report_title, headers, rows)
    filename = f"reporte_{report_type}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    return send_file(
        excel_file,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.route("/warnings", methods=["GET", "POST"])
def warnings():
    db = get_db()
    if request.method == "POST":
        contractor_id = request.form.get("contractor_id", "").strip()
        warning_date = request.form.get("warning_date", "").strip()
        warning_reason = request.form.get("warning_reason", "").strip()
        warning_comment = request.form.get("warning_comment", "").strip()

        contractor = query_one(
            """
            SELECT id, full_name, personnel_type
            FROM contractors
            WHERE id = ?
            """,
            (contractor_id,),
        )
        if contractor is None or contractor["personnel_type"] not in {"Contratista", "Transportista", "Proveedor"}:
            flash("Selecciona un contratista, transportista o proveedor valido.", "error")
            return redirect(url_for("warnings"))
        if not warning_date or not warning_reason:
            flash("Captura la fecha y el motivo de la amonestacion.", "error")
            return redirect(url_for("warnings"))
        try:
            parsed_warning_date = date.fromisoformat(warning_date)
        except ValueError:
            flash("La fecha de amonestacion no es valida.", "error")
            return redirect(url_for("warnings"))
        if parsed_warning_date > date.today():
            flash("La fecha de amonestacion no puede ser futura.", "error")
            return redirect(url_for("warnings"))

        db.execute(
            """
            INSERT INTO contractor_warnings (
                contractor_id, warning_date, warning_reason, warning_comment, created_by_user_id, created_at
            )
            VALUES (?, ?, ?, ?, ?, ?)
            """,
            (
                contractor_id,
                parsed_warning_date.isoformat(),
                warning_reason,
                warning_comment,
                get_current_user()["id"],
                datetime.now().isoformat(timespec="seconds"),
            ),
        )
        log_audit("create", "amonestacion", int(contractor_id), f"Amonestacion para {contractor['full_name']}: {warning_reason}")
        db.commit()
        flash(f"Amonestacion registrada para {contractor['full_name']}.", "success")
        return redirect(url_for("warnings"))

    personnel_rows = query_all(
        """
        SELECT contractors.id, contractors.full_name, contractors.personnel_type, contractors.curp,
               COALESCE(companies.name, contractors.company, 'Visitante') AS company,
               COALESCE(companies.rfc, '') AS rfc,
               contractors.badge_id
        FROM contractors
        LEFT JOIN companies ON companies.id = contractors.company_id
        WHERE contractors.personnel_type IN ('Contratista', 'Transportista', 'Proveedor')
        ORDER BY contractors.full_name
        """
    )
    warning_rows = query_all(
        """
        SELECT contractor_warnings.id, contractor_warnings.warning_date,
               contractor_warnings.warning_reason, contractor_warnings.warning_comment,
               contractors.full_name, contractors.personnel_type,
               COALESCE(companies.name, contractors.company, 'Visitante') AS company,
               contractors.badge_id,
               COALESCE(users.full_name, users.username, 'Sistema') AS created_by
        FROM contractor_warnings
        JOIN contractors ON contractors.id = contractor_warnings.contractor_id
        LEFT JOIN companies ON companies.id = contractors.company_id
        LEFT JOIN users ON users.id = contractor_warnings.created_by_user_id
        ORDER BY contractor_warnings.id DESC
        """
    )
    return render_template(
        "warnings.html",
        personnel_rows=personnel_rows,
        warning_rows=warning_rows,
    )


@app.post("/warnings/<int:warning_id>/delete")
@role_required("admin", "supervisor")
def delete_warning(warning_id: int):
    db = get_db()
    warning = query_one("SELECT id FROM contractor_warnings WHERE id = ?", (warning_id,))
    if warning is None:
        flash("No se encontro la amonestacion solicitada.", "error")
        return redirect(url_for("warnings"))

    db.execute("DELETE FROM contractor_warnings WHERE id = ?", (warning_id,))
    log_audit("delete", "amonestacion", warning_id, "Eliminacion de amonestacion")
    db.commit()
    flash("Amonestacion eliminada.", "success")
    return redirect(url_for("warnings"))

@app.route("/companies", methods=["GET", "POST"])
def companies():
    db = get_db()
    if request.method == "POST":
        name = request.form["name"].strip()
        rfc = request.form["rfc"].strip().upper()
        contact_name = request.form.get("contact_name", "").strip()
        contact_phone = request.form.get("contact_phone", "").strip()

        if not name or not rfc:
            flash("Captura al menos nombre y RFC de la empresa.", "error")
            return redirect(url_for("companies"))

        try:
            db.execute(
                """
                INSERT INTO companies (name, rfc, contact_name, contact_phone, created_at)
                VALUES (?, ?, ?, ?, ?)
                """,
                (
                    name,
                    rfc,
                    contact_name,
                    contact_phone,
                    datetime.now().isoformat(timespec="seconds"),
                ),
            )
            log_audit("create", "empresa", None, f"Alta de empresa {name}")
            db.commit()
            flash("Empresa registrada correctamente.", "success")
        except sqlite3.IntegrityError:
            flash("Ya existe una empresa registrada con ese RFC.", "error")
        return redirect(url_for("companies"))

    company_rows = query_all(
        """
        SELECT id, name, rfc, contact_name, contact_phone, created_at
        FROM companies
        ORDER BY name
        """
    )
    return render_template("companies.html", companies=company_rows)


@app.route("/courses", methods=["GET", "POST"])
def courses():
    db = get_db()
    if request.method == "POST":
        name = request.form.get("name", "").strip()
        if not name:
            flash("Captura el nombre del curso.", "error")
            return redirect(url_for("courses"))

        try:
            db.execute(
                """
                INSERT INTO course_catalog (name, created_at)
                VALUES (?, ?)
                """,
                (name, datetime.now().isoformat(timespec="seconds")),
            )
            log_audit("create", "curso_catalogo", None, f"Alta de curso {name}")
            db.commit()
            flash("Curso dado de alta correctamente.", "success")
        except sqlite3.IntegrityError:
            flash("Ese curso ya existe en el catalogo.", "error")
        return redirect(url_for("courses"))

    course_rows = get_course_catalog()
    return render_template("courses.html", courses=course_rows)


@app.post("/courses/<int:course_id>/delete")
@role_required("admin", "supervisor")
def delete_course(course_id: int):
    db = get_db()
    course = query_one("SELECT id, name FROM course_catalog WHERE id = ?", (course_id,))
    if course is None:
        flash("No se encontro el curso solicitado.", "error")
        return redirect(url_for("courses"))

    linked = query_one(
        "SELECT COUNT(*) AS total FROM contractor_courses WHERE course_catalog_id = ?",
        (course_id,),
    )
    if linked and linked["total"] > 0:
        flash("No se puede eliminar el curso porque ya fue asignado a contratistas.", "error")
        return redirect(url_for("courses"))

    db.execute("DELETE FROM course_catalog WHERE id = ?", (course_id,))
    log_audit("delete", "curso_catalogo", course_id, f"Eliminacion de curso {course['name']}")
    db.commit()
    flash(f"Curso eliminado: {course['name']}.", "success")
    return redirect(url_for("courses"))


def handle_personnel_creation(redirect_endpoint: str) -> tuple[bool, str]:
    db = get_db()
    full_name = request.form["full_name"].strip()
    personnel_type = normalize_personnel_type(request.form.get("personnel_type", "Contratista"))
    curp = request.form["curp"].strip().upper()
    phone = request.form.get("phone", "").strip()
    company_id = request.form.get("company_id", "").strip()

    if not full_name or not curp or not phone:
        flash("Completa nombre, tipo, CURP y celular.", "error")
        return False, redirect_endpoint

    existing_curp = find_curp_registration(curp)
    if existing_curp is not None:
        flash(
            f"La CURP ya esta registrada para {existing_curp['full_name']} en {existing_curp['company']}.",
            "error",
        )
        return False, redirect_endpoint

    resolved_company = resolve_personnel_company(personnel_type, company_id)
    if resolved_company is None:
        flash("Selecciona una empresa registrada para este tipo de personal.", "error")
        return False, redirect_endpoint
    company_name, resolved_company_id = resolved_company

    captured_photo_data = request.form.get("captured_photo_data", "").strip()
    try:
        if captured_photo_data:
            photo_path = save_camera_photo(captured_photo_data, PHOTO_UPLOAD_DIR)
        else:
            photo_path = save_upload(
                request.files.get("photo"),
                PHOTO_UPLOAD_DIR,
                ALLOWED_IMAGE_EXTENSIONS,
            )
    except ValueError:
        flash("La foto debe ser PNG, JPG, JPEG o WEBP.", "error")
        return False, redirect_endpoint

    badge_id = generate_badge_id(company_name)
    try:
        cursor = db.execute(
            """
            INSERT INTO contractors (
                full_name, personnel_type, curp, phone, photo_path, company, company_id, badge_id, created_at
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                full_name,
                personnel_type,
                curp,
                phone,
                photo_path,
                company_name,
                resolved_company_id,
                badge_id,
                datetime.now().isoformat(timespec="seconds"),
            ),
        )
        log_audit("create", "personal", cursor.lastrowid, f"Alta de personal {full_name}")
        db.commit()
        flash(f"Personal registrado correctamente. Clave generada: {badge_id}", "success")
        return True, "contractors"
    except sqlite3.IntegrityError:
        if photo_path:
            delete_static_file(photo_path)
        flash("No se pudo guardar el personal. Revisa si la CURP ya existe.", "error")
        return False, redirect_endpoint


@app.route("/companies/<int:company_id>/edit", methods=["GET", "POST"])
def edit_company(company_id: int):
    db = get_db()
    company = query_one(
        """
        SELECT id, name, rfc, contact_name, contact_phone, created_at
        FROM companies
        WHERE id = ?
        """,
        (company_id,),
    )
    if company is None:
        flash("No se encontro la empresa solicitada.", "error")
        return redirect(url_for("companies"))

    if request.method == "POST":
        name = request.form["name"].strip()
        rfc = request.form["rfc"].strip().upper()
        contact_name = request.form.get("contact_name", "").strip()
        contact_phone = request.form.get("contact_phone", "").strip()

        if not name or not rfc:
            flash("Captura al menos nombre y RFC de la empresa.", "error")
            return redirect(url_for("edit_company", company_id=company_id))

        duplicated_rfc = query_one(
            "SELECT id FROM companies WHERE rfc = ? AND id != ?",
            (rfc, company_id),
        )
        if duplicated_rfc is not None:
            flash("Ya existe otra empresa registrada con ese RFC.", "error")
            return redirect(url_for("edit_company", company_id=company_id))

        db.execute(
            """
            UPDATE companies
            SET name = ?, rfc = ?, contact_name = ?, contact_phone = ?
            WHERE id = ?
            """,
            (name, rfc, contact_name, contact_phone, company_id),
        )
        db.execute(
            """
            UPDATE contractors
            SET company = ?
            WHERE company_id = ?
            """,
            (name, company_id),
        )
        log_audit("update", "empresa", company_id, f"Actualizacion de empresa {name}")
        db.commit()
        flash("Empresa actualizada correctamente.", "success")
        return redirect(url_for("companies"))

    return render_template("edit_company.html", company=company)


@app.post("/companies/<int:company_id>/delete")
@role_required("admin", "supervisor")
def delete_company(company_id: int):
    db = get_db()
    company = query_one("SELECT id, name FROM companies WHERE id = ?", (company_id,))
    if company is None:
        flash("No se encontro la empresa solicitada.", "error")
        return redirect(url_for("companies"))

    linked_contractors = query_one(
        "SELECT COUNT(*) AS total FROM contractors WHERE company_id = ?",
        (company_id,),
    )
    if linked_contractors and linked_contractors["total"] > 0:
        flash(
            "No se puede eliminar la empresa porque tiene contratistas asociados. Primero reasignalos o eliminalos.",
            "error",
        )
        return redirect(url_for("companies"))

    db.execute("DELETE FROM companies WHERE id = ?", (company_id,))
    log_audit("delete", "empresa", company_id, f"Eliminacion de empresa {company['name']}")
    db.commit()
    flash(f"Empresa eliminada: {company['name']}.", "success")
    return redirect(url_for("companies"))


@app.route("/contractors", methods=["GET"])
def contractors():
    selected_company = request.args.get("company_id", "").strip()
    search_term = request.args.get("q", "").strip()

    params: list[str] = []
    sql = """
        SELECT contractors.id, contractors.full_name, contractors.personnel_type, contractors.curp, contractors.phone,
               contractors.photo_path, COALESCE(companies.name, contractors.company, 'Visitante') AS company,
               COALESCE(companies.rfc, '-') AS rfc,
               contractors.badge_id, contractors.blocked_until, contractors.block_reason,
               contractors.block_comment, contractors.created_at
        FROM contractors
        LEFT JOIN companies ON companies.id = contractors.company_id
    """
    clauses: list[str] = []
    if selected_company:
        clauses.append("companies.id = ?")
        params.append(selected_company)
    if search_term:
        clauses.append(
            """
            (
                contractors.full_name LIKE ?
                OR contractors.curp LIKE ?
                OR contractors.phone LIKE ?
                OR contractors.badge_id LIKE ?
                OR companies.name LIKE ?
            )
            """
        )
        like_term = f"%{search_term}%"
        params.extend([like_term, like_term, like_term, like_term, like_term])
    if clauses:
        sql += " WHERE " + " AND ".join(clauses)
    sql += " ORDER BY contractors.id DESC"

    contractor_rows = [enrich_block_status(row) for row in query_all(sql, tuple(params))]
    company_rows = get_company_options()
    return render_template(
        "contractors.html",
        contractors=contractor_rows,
        companies=company_rows,
        selected_company=selected_company,
        search_term=search_term,
    )


@app.route("/contractors/new", methods=["GET", "POST"])
def new_contractor():
    if request.method == "POST":
        _, redirect_endpoint = handle_personnel_creation("new_contractor")
        return redirect(url_for(redirect_endpoint))

    return render_template(
        "new_contractor.html",
        companies=get_company_options(),
        personnel_types=PERSONNEL_TYPES,
    )

@app.get("/contractors/<int:contractor_id>")
def contractor_detail(contractor_id: int):
    contractor = query_one(
        """
        SELECT contractors.id, contractors.full_name, contractors.personnel_type, contractors.curp, contractors.phone,
               contractors.photo_path, COALESCE(companies.name, contractors.company, 'Visitante') AS company,
               COALESCE(companies.rfc, '-') AS rfc,
               contractors.badge_id, contractors.blocked_until, contractors.block_reason,
               contractors.block_comment, contractors.created_at
        FROM contractors
        LEFT JOIN companies ON companies.id = contractors.company_id
        WHERE contractors.id = ?
        """,
        (contractor_id,),
    )
    contractor = enrich_block_status(contractor)
    if contractor is None:
        flash("No se encontro el personal solicitado.", "error")
        return redirect(url_for("contractors"))

    courses = get_contractor_courses(contractor_id)
    block_history = query_all(
        """
        SELECT id, blocked_on, blocked_until, duration_label, block_reason, block_comment
        FROM contractor_block_history
        WHERE contractor_id = ?
        ORDER BY id DESC
        """,
        (contractor_id,),
    )
    warning_history = query_all(
        """
        SELECT contractor_warnings.id, contractor_warnings.warning_date,
               contractor_warnings.warning_reason, contractor_warnings.warning_comment,
               COALESCE(users.full_name, users.username, 'Sistema') AS created_by
        FROM contractor_warnings
        LEFT JOIN users ON users.id = contractor_warnings.created_by_user_id
        WHERE contractor_id = ?
        ORDER BY contractor_warnings.id DESC
        """,
        (contractor_id,),
    )
    badge_status, badge_tone = get_badge_status(courses)
    return render_template(
        "contractor_detail.html",
        contractor=contractor,
        courses=courses,
        block_history=block_history,
        warning_history=warning_history,
        available_courses=get_course_catalog(),
        badge_status=badge_status,
        badge_tone=badge_tone,
    )


@app.post("/contractors/<int:contractor_id>/courses")
def add_contractor_course(contractor_id: int):
    db = get_db()
    contractor = query_one("SELECT id, full_name FROM contractors WHERE id = ?", (contractor_id,))
    if contractor is None:
        flash("No se encontro el contratista solicitado.", "error")
        return redirect(url_for("contractors"))

    course_catalog_id = request.form.get("course_catalog_id", "").strip()
    taken_on_value = request.form.get("taken_on", "").strip()
    document_file = request.files.get("document")

    if not course_catalog_id or not taken_on_value or document_file is None or not document_file.filename:
        flash("Selecciona el curso, fecha en que lo tomo y el documento del curso.", "error")
        return redirect(url_for("contractor_detail", contractor_id=contractor_id))

    course_catalog = query_one(
        "SELECT id, name FROM course_catalog WHERE id = ?",
        (course_catalog_id,),
    )
    if course_catalog is None:
        flash("El curso seleccionado no existe en el catalogo.", "error")
        return redirect(url_for("contractor_detail", contractor_id=contractor_id))

    try:
        document_path = save_upload(
            document_file,
            COURSE_UPLOAD_DIR,
            ALLOWED_DOCUMENT_EXTENSIONS,
        )
        if document_path is None:
            raise ValueError
        course_payload = build_course_payload(course_catalog["name"], taken_on_value, document_path)
    except ValueError:
        if "document_path" in locals():
            delete_static_file(document_path)
        flash("El documento debe ser PDF, PNG, JPG, JPEG o WEBP y la fecha debe ser valida.", "error")
        return redirect(url_for("contractor_detail", contractor_id=contractor_id))

    db.execute(
        """
        INSERT INTO contractor_courses (
            contractor_id, course_catalog_id, course_name, taken_on, expires_on, document_path, created_at
        )
        VALUES (?, ?, ?, ?, ?, ?, ?)
        """,
        (
            contractor_id,
            course_catalog["id"],
            course_payload["course_name"],
            course_payload["taken_on"],
            course_payload["expires_on"],
            course_payload["document_path"],
            datetime.now().isoformat(timespec="seconds"),
        ),
    )
    log_audit("create", "curso_personal", contractor_id, f"Curso agregado: {course_payload['course_name']}")
    db.commit()
    flash("Curso registrado correctamente.", "success")
    return redirect(url_for("contractor_detail", contractor_id=contractor_id))


@app.post("/contractor-courses/<int:course_id>/delete")
@role_required("admin", "supervisor")
def delete_contractor_course(course_id: int):
    db = get_db()
    course = query_one(
        "SELECT id, contractor_id, document_path, course_name FROM contractor_courses WHERE id = ?",
        (course_id,),
    )
    if course is None:
        flash("No se encontro el curso solicitado.", "error")
        return redirect(url_for("contractors"))

    delete_static_file(course["document_path"])
    db.execute("DELETE FROM contractor_courses WHERE id = ?", (course_id,))
    log_audit("delete", "curso_personal", course_id, f"Curso eliminado: {course['course_name']}")
    db.commit()
    flash(f"Curso eliminado: {course['course_name']}.", "success")
    return redirect(url_for("contractor_detail", contractor_id=course["contractor_id"]))


@app.route("/contractors/<int:contractor_id>/edit", methods=["GET", "POST"])
def edit_contractor(contractor_id: int):
    db = get_db()
    contractor = query_one(
        """
        SELECT id, full_name, personnel_type, curp, phone, photo_path, company_id, badge_id
        FROM contractors
        WHERE id = ?
        """,
        (contractor_id,),
    )
    if contractor is None:
        flash("No se encontro el contratista solicitado.", "error")
        return redirect(url_for("contractors"))

    if request.method == "POST":
        full_name = request.form["full_name"].strip()
        personnel_type = normalize_personnel_type(request.form.get("personnel_type", "Contratista"))
        curp = request.form["curp"].strip().upper()
        phone = request.form.get("phone", "").strip()
        company_id = request.form.get("company_id", "").strip()

        if not full_name or not curp or not phone:
            flash("Completa nombre, tipo, CURP y celular.", "error")
            return redirect(url_for("edit_contractor", contractor_id=contractor_id))

        existing_curp = find_curp_registration(curp, exclude_contractor_id=contractor_id)
        if existing_curp is not None:
            flash(
                f"La CURP ya esta registrada para {existing_curp['full_name']} en {existing_curp['company']}.",
                "error",
            )
            return redirect(url_for("edit_contractor", contractor_id=contractor_id))

        resolved_company = resolve_personnel_company(personnel_type, company_id)
        if resolved_company is None:
            flash("Selecciona una empresa registrada para este tipo de personal.", "error")
            return redirect(url_for("edit_contractor", contractor_id=contractor_id))
        company_name, resolved_company_id = resolved_company

        captured_photo_data = request.form.get("captured_photo_data", "").strip()
        try:
            if captured_photo_data:
                photo_path = save_camera_photo(
                    captured_photo_data,
                    PHOTO_UPLOAD_DIR,
                    current_relative_path=contractor["photo_path"],
                )
            else:
                photo_path = save_upload(
                    request.files.get("photo"),
                    PHOTO_UPLOAD_DIR,
                    ALLOWED_IMAGE_EXTENSIONS,
                    current_relative_path=contractor["photo_path"],
                )
        except ValueError:
            flash("La foto debe ser PNG, JPG, JPEG o WEBP.", "error")
            return redirect(url_for("edit_contractor", contractor_id=contractor_id))

        db.execute(
            """
            UPDATE contractors
            SET full_name = ?, personnel_type = ?, curp = ?, phone = ?, photo_path = ?, company = ?, company_id = ?
            WHERE id = ?
            """,
            (full_name, personnel_type, curp, phone, photo_path, company_name, resolved_company_id, contractor_id),
        )
        log_audit("update", "personal", contractor_id, f"Actualizacion de personal {full_name}")
        db.commit()
        flash("Personal actualizado correctamente.", "success")
        return redirect(url_for("contractor_detail", contractor_id=contractor_id))

    company_rows = get_company_options()
    return render_template("edit_contractor.html", contractor=contractor, companies=company_rows)


@app.post("/contractors/<int:contractor_id>/block")
@role_required("admin", "supervisor")
def block_contractor(contractor_id: int):
    db = get_db()
    contractor = query_one("SELECT id, full_name FROM contractors WHERE id = ?", (contractor_id,))
    if contractor is None:
        flash("No se encontro el personal solicitado.", "error")
        return redirect(url_for("contractors"))

    duration_key = request.form.get("duration", "").strip()
    block_reason = request.form.get("block_reason", "").strip()
    block_comment = request.form.get("block_comment", "").strip()
    blocked_until = calculate_block_until(duration_key)
    duration_label = get_block_duration_label(duration_key)
    if duration_key not in {option[0] for option in BLOCK_DURATION_OPTIONS} or not block_reason:
        flash("Selecciona tiempo de veto y captura el motivo del bloqueo.", "error")
        return redirect(url_for("contractors"))

    db.execute(
        """
        UPDATE contractors
        SET blocked_until = ?, block_reason = ?, block_comment = ?
        WHERE id = ?
        """,
        (blocked_until.isoformat() if blocked_until else None, block_reason, block_comment, contractor_id),
    )
    db.execute(
        """
        INSERT INTO contractor_block_history (
            contractor_id, blocked_on, blocked_until, duration_label, block_reason, block_comment
        )
        VALUES (?, ?, ?, ?, ?, ?)
        """,
        (
            contractor_id,
            datetime.now().isoformat(timespec="seconds"),
            blocked_until.isoformat() if blocked_until else None,
            duration_label,
            block_reason,
            block_comment,
        ),
    )
    log_audit("create", "bloqueo", contractor_id, f"Bloqueo de {contractor['full_name']}: {block_reason}")
    db.commit()
    flash(f"Personal bloqueado: {contractor['full_name']}.", "success")
    return redirect(url_for("contractors"))


@app.post("/contractors/<int:contractor_id>/unblock")
@role_required("admin", "supervisor")
def unblock_contractor(contractor_id: int):
    db = get_db()
    contractor = query_one("SELECT id, full_name FROM contractors WHERE id = ?", (contractor_id,))
    if contractor is None:
        flash("No se encontro el personal solicitado.", "error")
        return redirect(url_for("contractors"))

    db.execute(
        """
        UPDATE contractors
        SET blocked_until = NULL, block_reason = NULL, block_comment = NULL
        WHERE id = ?
        """,
        (contractor_id,),
    )
    log_audit("update", "bloqueo", contractor_id, f"Retiro de bloqueo para {contractor['full_name']}")
    db.commit()
    flash(f"Bloqueo retirado para {contractor['full_name']}.", "success")
    return redirect(url_for("contractors"))


@app.post("/block-history/<int:history_id>/delete")
@role_required("admin", "supervisor")
def delete_block_history(history_id: int):
    db = get_db()
    history = query_one(
        "SELECT id, contractor_id FROM contractor_block_history WHERE id = ?",
        (history_id,),
    )
    if history is None:
        flash("No se encontro el registro de bloqueo.", "error")
        return redirect(url_for("contractors"))

    db.execute("DELETE FROM contractor_block_history WHERE id = ?", (history_id,))
    log_audit("delete", "bloqueo", history_id, "Eliminacion de historial de bloqueo")
    db.commit()
    flash("Registro de bloqueo eliminado.", "success")
    return redirect(url_for("contractor_detail", contractor_id=history["contractor_id"]))


@app.post("/contractors/<int:contractor_id>/delete")
@role_required("admin", "supervisor")
def delete_contractor(contractor_id: int):
    db = get_db()
    contractor = query_one(
        "SELECT id, full_name, photo_path FROM contractors WHERE id = ?",
        (contractor_id,),
    )
    if contractor is None:
        flash("No se encontro el contratista solicitado.", "error")
        return redirect(url_for("contractors"))

    course_files = query_all(
        "SELECT document_path FROM contractor_courses WHERE contractor_id = ?",
        (contractor_id,),
    )
    for course_file in course_files:
        delete_static_file(course_file["document_path"])
    delete_static_file(contractor["photo_path"])

    db.execute("DELETE FROM entries WHERE contractor_id = ?", (contractor_id,))
    db.execute("DELETE FROM contractor_courses WHERE contractor_id = ?", (contractor_id,))
    db.execute("DELETE FROM contractors WHERE id = ?", (contractor_id,))
    log_audit("delete", "personal", contractor_id, f"Eliminacion de personal {contractor['full_name']}")
    db.commit()
    flash(f"Contratista eliminado: {contractor['full_name']}.", "success")
    return redirect(url_for("contractors"))

@app.route("/entries", methods=["GET", "POST"])
def entries():
    db = get_db()
    if request.method == "POST":
        action = request.form.get("action", "manual").strip()
        contractor_id = request.form.get("contractor_id", "").strip()
        badge_id = request.form.get("badge_id", "").strip().upper()
        qr_value = request.form.get("qr_value", "").strip()
        notes = request.form.get("notes", "").strip()

        if action in {"qr_checkin", "qr_checkout"}:
            scan_identifier = extract_scan_identifier(qr_value)
            if not scan_identifier:
                flash("Escanea un QR valido para continuar.", "error")
                return redirect(url_for("entries"))

            contractor = query_one(
                """
                SELECT contractors.id, contractors.full_name, contractors.personnel_type, contractors.badge_id,
                       contractors.curp, contractors.blocked_until, contractors.block_reason,
                       contractors.block_comment,
                       COALESCE(companies.name, contractors.company, 'Visitante') AS company
                FROM contractors
                LEFT JOIN companies ON companies.id = contractors.company_id
                WHERE UPPER(contractors.curp) = ? OR UPPER(contractors.badge_id) = ?
                """,
                (scan_identifier, scan_identifier),
            )
            contractor = enrich_block_status(contractor)
            if contractor is None:
                flash("El QR no corresponde a un personal registrado.", "error")
                return redirect(url_for("entries"))
            if contractor["is_blocked"]:
                flash(
                    f"Acceso bloqueado para {contractor['full_name']} hasta {contractor['blocked_until']}. Motivo: {contractor['block_reason']}.",
                    "error",
                )
                return redirect(url_for("entries"))

            open_entry = query_one(
                """
                SELECT id FROM entries
                WHERE contractor_id = ? AND check_out IS NULL
                """,
                (contractor["id"],),
            )

            if action == "qr_checkin":
                if not notes:
                    flash("Captura el motivo de visita para registrar el acceso.", "error")
                    return redirect(url_for("entries"))
                if open_entry is not None:
                    flash("Ese contratista ya tiene una entrada activa.", "error")
                    return redirect(url_for("entries"))

                db.execute(
                    """
                    INSERT INTO entries (contractor_id, check_in, notes)
                    VALUES (?, ?, ?)
                    """,
                    (contractor["id"], datetime.now().isoformat(timespec="seconds"), notes),
                )
                log_audit("create", "entrada", contractor["id"], f"Entrada QR para {contractor['full_name']}")
                db.commit()
                flash(f"Entrada QR registrada para {contractor['full_name']}.", "success")
                return redirect(url_for("index"))

            if open_entry is None:
                flash("Ese contratista no tiene una entrada activa para registrar salida.", "error")
                return redirect(url_for("entries"))

            db.execute(
                """
                UPDATE entries
                SET check_out = ?
                WHERE id = ?
                """,
                (datetime.now().isoformat(timespec="seconds"), open_entry["id"]),
            )
            log_audit("update", "salida", open_entry["id"], f"Salida QR para {contractor['full_name']}")
            db.commit()
            flash(f"Salida QR registrada para {contractor['full_name']}.", "success")
            return redirect(url_for("index"))

        contractor = None
        if contractor_id:
            contractor = query_one(
                """
                SELECT id, full_name, personnel_type, badge_id, blocked_until, block_reason, block_comment
                FROM contractors
                WHERE id = ?
                """,
                (contractor_id,),
            )
        elif badge_id:
            contractor = query_one(
                """
                SELECT id, full_name, personnel_type, badge_id, blocked_until, block_reason, block_comment
                FROM contractors
                WHERE badge_id = ?
                """,
                (badge_id,),
            )
        contractor = enrich_block_status(contractor)

        if contractor is None:
            flash("Selecciona un personal registrado o captura un ID valido.", "error")
            return redirect(url_for("entries"))
        if contractor["is_blocked"]:
            flash(
                f"Acceso bloqueado para {contractor['full_name']} hasta {contractor['blocked_until']}. Motivo: {contractor['block_reason']}.",
                "error",
            )
            return redirect(url_for("entries"))

        if not notes:
            flash("Captura el motivo de visita para registrar el acceso.", "error")
            return redirect(url_for("entries"))

        open_entry = query_one(
            """
            SELECT id FROM entries
            WHERE contractor_id = ? AND check_out IS NULL
            """,
            (contractor["id"],),
        )

        if open_entry is not None:
            flash("Ese contratista ya tiene una entrada activa.", "error")
            return redirect(url_for("entries"))

        db.execute(
            """
            INSERT INTO entries (contractor_id, check_in, notes)
            VALUES (?, ?, ?)
            """,
            (contractor["id"], datetime.now().isoformat(timespec="seconds"), notes),
        )
        log_audit("create", "entrada", contractor["id"], f"Entrada manual para {contractor['full_name']}")
        db.commit()
        flash(f"Entrada registrada para {contractor['full_name']}.", "success")
        return redirect(url_for("index"))

    selected_company = request.args.get("company_id", "").strip()
    selected_contractor = request.args.get("contractor_id", "").strip()

    companies = get_company_options()
    params: list[str] = []
    sql = """
        SELECT contractors.id, contractors.full_name, contractors.personnel_type,
               COALESCE(companies.name, contractors.company, 'Visitante') AS company,
               contractors.badge_id, companies.id AS company_id, contractors.blocked_until,
               contractors.block_reason, contractors.block_comment
        FROM contractors
        LEFT JOIN companies ON companies.id = contractors.company_id
    """
    selected_type = request.args.get("personnel_type", "").strip()
    clauses: list[str] = []
    if selected_company:
        clauses.append("companies.id = ?")
        params.append(selected_company)
    if selected_type:
        clauses.append("contractors.personnel_type = ?")
        params.append(selected_type)
    if selected_contractor:
        clauses.append("contractors.id = ?")
        params.append(selected_contractor)
    if clauses:
        sql += " WHERE " + " AND ".join(clauses)
    sql += " ORDER BY contractors.full_name"
    contractor_rows = [enrich_block_status(row) for row in query_all(sql, tuple(params))]

    contractor_detail = None
    if selected_contractor:
        contractor_detail = query_one(
            """
            SELECT contractors.id, contractors.full_name, contractors.personnel_type, contractors.phone,
                   COALESCE(companies.name, contractors.company, 'Visitante') AS company, contractors.badge_id,
                   contractors.blocked_until, contractors.block_reason, contractors.block_comment
            FROM contractors
            LEFT JOIN companies ON companies.id = contractors.company_id
            WHERE contractors.id = ?
            """,
            (selected_contractor,),
        )
        contractor_detail = enrich_block_status(contractor_detail)

    return render_template(
        "entries.html",
        contractors=contractor_rows,
        companies=companies,
        selected_company=selected_company,
        selected_type=selected_type,
        selected_contractor=selected_contractor,
        contractor_detail=contractor_detail,
    )


@app.get("/labels/<int:contractor_id>")
def label(contractor_id: int):
    contractor = query_one(
        """
        SELECT contractors.id, contractors.full_name, contractors.personnel_type, contractors.curp, contractors.phone,
               contractors.photo_path, COALESCE(companies.name, contractors.company, 'Visitante') AS company,
               COALESCE(companies.rfc, '-') AS rfc,
               contractors.badge_id, contractors.created_at
        FROM contractors
        LEFT JOIN companies ON companies.id = contractors.company_id
        WHERE contractors.id = ?
        """,
        (contractor_id,),
    )
    if contractor is None:
        flash("No se encontro el contratista solicitado.", "error")
        return redirect(url_for("contractors"))

    courses = get_contractor_courses(contractor_id)
    badge_status, badge_tone = get_badge_status(courses)
    qr_code = build_qr_code(contractor, courses, badge_status)
    photo_version = None
    if contractor["photo_path"]:
        photo_file = STATIC_DIR / contractor["photo_path"]
        if photo_file.exists():
            photo_version = int(photo_file.stat().st_mtime)
    return render_template(
        "label.html",
        contractor=contractor,
        courses=courses,
        badge_status=badge_status,
        badge_tone=badge_tone,
        qr_code=qr_code,
        photo_version=photo_version,
    )


@app.post("/entries/<int:entry_id>/checkout")
def checkout(entry_id: int):
    db = get_db()
    entry = query_one(
        """
        SELECT entries.id, contractors.full_name
        FROM entries
        JOIN contractors ON contractors.id = entries.contractor_id
        WHERE entries.id = ?
        """,
        (entry_id,),
    )
    db.execute(
        """
        UPDATE entries
        SET check_out = ?
        WHERE id = ? AND check_out IS NULL
        """,
        (datetime.now().isoformat(timespec="seconds"), entry_id),
    )
    if entry is not None:
        log_audit("update", "salida", entry_id, f"Salida manual para {entry['full_name']}")
    db.commit()
    flash("Salida registrada correctamente.", "success")
    return redirect(url_for("index"))


if __name__ == "__main__":
    init_db()
    app.run(debug=True)
