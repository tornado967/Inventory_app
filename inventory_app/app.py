import csv
import os
import re
import secrets
from datetime import datetime, timedelta
from functools import wraps
from io import BytesIO, StringIO
from urllib.parse import urlparse
from xml.sax.saxutils import escape

from flask import (
    Flask,
    Response,
    abort,
    flash,
    has_request_context,
    jsonify,
    redirect,
    render_template,
    request,
    send_file,
    session as flask_session,
    url_for,
)
from flask_login import (
    LoginManager,
    UserMixin,
    current_user,
    login_required,
    login_user,
    logout_user,
)
from flask_sqlalchemy import SQLAlchemy
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import landscape, letter
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import LongTable, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
from sqlalchemy import func, inspect, or_, text
from sqlalchemy.orm import selectinload
from werkzeug.security import check_password_hash, generate_password_hash


def get_bool_env(name, default=False):
    value = os.getenv(name)
    if value is None:
        return default
    return value.strip().lower() in {"1", "true", "yes", "on"}


def build_runtime_config():
    secret_key = (os.getenv("SECRET_KEY") or "").strip()
    using_demo_secret_key = not secret_key
    if using_demo_secret_key:
        secret_key = "local-demo-only-secret-key"

    admin_username = (os.getenv("ADMIN_USERNAME") or "").strip()
    admin_email = (os.getenv("ADMIN_EMAIL") or "").strip()
    admin_password = os.getenv("ADMIN_PASSWORD") or ""
    using_demo_admin_credentials = not all((admin_username, admin_email, admin_password))

    if using_demo_admin_credentials:
        admin_username = "admin"
        admin_email = "admin@example.com"
        admin_password = "admin"

    return {
        "SECRET_KEY": secret_key,
        "SQLALCHEMY_DATABASE_URI": "sqlite:///inventory.db",
        "SQLALCHEMY_TRACK_MODIFICATIONS": False,
        "SESSION_COOKIE_HTTPONLY": True,
        "SESSION_COOKIE_SAMESITE": "Lax",
        "SESSION_COOKIE_SECURE": get_bool_env("SESSION_COOKIE_SECURE", default=False),
        "REMEMBER_COOKIE_HTTPONLY": True,
        "REMEMBER_COOKIE_SAMESITE": "Lax",
        "SEEDED_ADMIN_USERNAME": admin_username,
        "SEEDED_ADMIN_EMAIL": admin_email,
        "SEEDED_ADMIN_PASSWORD": admin_password,
        "USING_DEMO_SECRET_KEY": using_demo_secret_key,
        "USING_DEMO_ADMIN_CREDENTIALS": using_demo_admin_credentials,
    }


app = Flask(__name__)
app.config.update(build_runtime_config())

if app.config["USING_DEMO_SECRET_KEY"]:
    app.logger.warning(
        "SECRET_KEY environment variable is not set. Using a fallback demo key for local development only."
    )

if app.config["USING_DEMO_ADMIN_CREDENTIALS"]:
    app.logger.warning(
        "ADMIN_USERNAME / ADMIN_EMAIL / ADMIN_PASSWORD are not fully configured. "
        "Using demo administrator credentials (admin / admin) for local demonstration only."
    )

db = SQLAlchemy(app)
login_manager = LoginManager(app)
login_manager.login_view = "login"
login_manager.login_message = "Войдите, чтобы открыть эту страницу."
login_manager.login_message_category = "warning"
database_initialized = False

DEFAULT_ZONES = [f"Зона {number}" for number in range(1, 6)]
LEGACY_DEFAULT_ZONES = [f"Zone {number}" for number in range(1, 6)]
BOOKS_PER_PAGE = 5
SEEDED_BOOKS_PER_ZONE = 10
SEEDED_COPIES_PER_BOOK = 5
SEEDED_BOOK_ISBN_PREFIX = "978700000"
MIN_DISTINCT_BOOKS_PER_ZONE = 50
GENERATED_BOOK_ISBN_PREFIX = "979100000"
GENERATED_RFID_PREFIX = "RFID-BULK"
MIN_RENTED_BOOKS_PER_ZONE = 6
MIN_OVERDUE_RENTED_BOOKS_PER_ZONE = 2
MIN_LOST_BOOKS_PER_ZONE = 2
SEEDED_FOUND_SCANS_PER_ZONE = 35
SEEDED_MISPLACED_SCANS_PER_ZONE = 4
SEEDED_UNKNOWN_SCANS_PER_ZONE = 2
SEEDED_SESSION_NAME_PREFIX = "Демо-сеанс"
LEGACY_SEEDED_SESSION_NAME_PREFIX = "Seeded Demo Session"
SESSION_SCOPE_SINGLE = "single_zone"
SESSION_SCOPE_ALL = "all_zones"
ALL_ZONES_LABEL = "Все 5 зон"
ROLE_ADMIN = "admin"
ROLE_CLERK = "librarian"
ROLE_INSPECTOR = "inspector"
INVENTORY_STAFF_ROLES = (ROLE_ADMIN, ROLE_CLERK, ROLE_INSPECTOR)
RESULT_DISCREPANCY_STATUSES = ("missing", "misplaced", "unknown", "rented_out")
XLSX_MIME_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
PDF_MIME_TYPE = "application/pdf"
PDF_FONT_CANDIDATE_PATHS = [
    "/System/Library/Fonts/Supplemental/Arial.ttf",
    "/System/Library/Fonts/Supplemental/Arial Unicode.ttf",
    "/System/Library/Fonts/Supplemental/Verdana.ttf",
    "/Library/Fonts/Arial.ttf",
    "/Library/Fonts/Arial Unicode.ttf",
    "/Library/Fonts/Verdana.ttf",
    "C:/Windows/Fonts/arial.ttf",
    "C:/Windows/Fonts/arialuni.ttf",
    "C:/Windows/Fonts/calibri.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
    "/usr/share/fonts/truetype/noto/NotoSans-Regular.ttf",
]
LEGACY_ZONE_READER_PATTERN = re.compile(r"^(?P<zone>.+?) Reader (?P<number>\d{2})$")
LEGACY_COLLECTION_BOOK_PATTERN = re.compile(
    r"^(?P<zone>.+?) Collection Book (?P<number>\d{2})$"
)
LEGACY_TEST_BOOK_PATTERN = re.compile(r"^(?P<zone>.+?) Test Book (?P<number>\d{4})$")
LEGACY_ZONE_AUTHOR_PATTERN = re.compile(r"^Zone (?P<zone>\d+) Author (?P<number>\d{2})$")
LEGACY_DEMO_AUTHOR_PATTERN = re.compile(r"^Demo Author (?P<number>\d{2})$")
LEGACY_ZONE_PRESS_PATTERN = re.compile(r"^(?P<zone>.+?) Press$")
LEGACY_ACADEMIC_DEMO_PRESS_PATTERN = re.compile(r"^Academic Demo Press (?P<number>\d+)$")
CRITICAL_ACTIVITY_ACTIONS = {
    "login_failed",
    "access_denied",
    "csrf_failed",
    "password_policy_failed",
}
WEAK_PASSWORD_VALUES = {
    "password",
    "12345678",
    "qwerty123",
    "adminadmin",
    "admin",
}
MAX_USERNAME_LENGTH = 80
MAX_EMAIL_LENGTH = 120
MAX_RFID_LENGTH = 100
MAX_SESSION_NAME_LENGTH = 200
MAX_ZONE_NAME_LENGTH = 100
MAX_BORROWER_NAME_LENGTH = 120
MAX_NOTES_LENGTH = 1000
ROLE_LABELS = {
    ROLE_ADMIN: "Administrator / Администратор",
    ROLE_CLERK: "Librarian / Библиотекарь",
    ROLE_INSPECTOR: "Руководитель / Инспектор",
}

ROLE_LABELS = {
    ROLE_ADMIN: "Администратор",
    ROLE_CLERK: "Библиотекарь",
    ROLE_INSPECTOR: "Инспектор",
}
COPY_STATUS_LABELS = {
    "available": "В наличии",
    "rented": "Выдана",
    "lost": "Утеряна",
}
RESULT_STATUS_LABELS = {
    "found": "Найдено",
    "rented_out": "Выдано",
    "missing": "Отсутствует",
    "misplaced": "Не на месте",
    "unknown": "Неизвестно",
}
SESSION_STATUS_LABELS = {
    "active": "Активен",
    "completed": "Завершен",
}
ENTITY_TYPE_LABELS = {
    "activity_log": "Журнал активности",
    "admin": "Администрирование",
    "copy": "Экземпляр",
    "export": "Экспорт",
    "inspection_result": "Результат проверки",
    "inventory_session": "Сеанс инвентаризации",
    "route": "Маршрут",
    "storage_zone": "Зона хранения",
    "user": "Пользователь",
}

COPY_STATUS_ALIASES = {
    "available": "available",
    "in_stock": "available",
    "on_shelf": "available",
    "found": "available",
    "rented": "rented",
    "checked_out": "rented",
    "borrowed": "rented",
    "loaned": "rented",
    "on_loan": "rented",
    "lost": "lost",
    "missing": "lost",
    "not_found": "lost",
}

RESULT_STATUS_ALIASES = {
    "found": "found",
    "rented": "rented_out",
    "rented_out": "rented_out",
    "missing": "missing",
    "not_found": "missing",
    "misplaced": "misplaced",
    "unknown": "unknown",
    "lost": "missing",
}
pdf_export_font_name = None


def normalize_role_name(role_name):
    return (role_name or "").strip().lower()


def user_is_active(user=None):
    user_obj = user if user is not None else current_user
    if not user_obj:
        return False
    if hasattr(user_obj, "active"):
        return bool(getattr(user_obj, "active"))
    if hasattr(user_obj, "is_authenticated") and not getattr(user_obj, "is_authenticated", False):
        return False
    return bool(getattr(user_obj, "is_active", True))


def get_user_role_name(user=None):
    role_holder = user if user is not None else current_user
    role = getattr(role_holder, "role", None)
    return normalize_role_name(getattr(role, "name", None))


def user_has_any_role(*roles, user=None):
    allowed_roles = {normalize_role_name(role) for role in roles if role}
    if not allowed_roles:
        return False
    if not user_is_active(user=user):
        return False
    return get_user_role_name(user=user) in allowed_roles


def get_role_label(role_name):
    normalized_name = normalize_role_name(role_name)
    return ROLE_LABELS.get(normalized_name, (role_name or "Неизвестно").replace("_", " ").title())


def get_copy_status_label(status):
    return COPY_STATUS_LABELS.get(normalize_copy_status(status), "Неизвестно")


def get_result_status_label(status):
    return RESULT_STATUS_LABELS.get(normalize_result_status(status), "Неизвестно")


def get_session_status_label(status):
    normalized_status = safe_text(status).strip().lower()
    return SESSION_STATUS_LABELS.get(normalized_status, "Неизвестно")


def format_boolean_label(value):
    return "Да" if value else "Нет"


def get_activity_username_label(username):
    cleaned_username = safe_text(username).strip()
    if not cleaned_username or cleaned_username in {"Anonymous", "Анонимно"}:
        return "Анонимно"
    return cleaned_username


def get_entity_type_label(entity_type):
    normalized_type = safe_text(entity_type).strip().lower()
    return ENTITY_TYPE_LABELS.get(normalized_type, safe_text(entity_type).strip() or "-")


def current_user_can_view_books():
    return user_has_any_role(*INVENTORY_STAFF_ROLES)


def current_user_can_manage_circulation():
    return user_has_any_role(ROLE_ADMIN, ROLE_CLERK)


def current_user_can_run_inventory():
    return user_has_any_role(*INVENTORY_STAFF_ROLES)


def current_user_can_create_inventory_sessions():
    return user_has_any_role(ROLE_ADMIN, ROLE_INSPECTOR)


def current_user_can_view_admin():
    return user_has_any_role(ROLE_ADMIN)


def admin_password_change_required(user=None):
    user_obj = user if user is not None else current_user
    if not user_obj:
        return False
    if hasattr(user_obj, "is_authenticated") and not getattr(user_obj, "is_authenticated", False):
        return False
    if get_user_role_name(user_obj) != ROLE_ADMIN:
        return False
    return bool(getattr(user_obj, "password_change_required", False))


def get_primary_admin_user():
    return (
        User.query.join(Role)
        .filter(Role.name == ROLE_ADMIN)
        .order_by(User.id.asc())
        .first()
    )


def temporary_admin_login_available():
    if not app.config["USING_DEMO_ADMIN_CREDENTIALS"]:
        return False
    primary_admin = get_primary_admin_user()
    return bool(primary_admin and getattr(primary_admin, "password_change_required", False))


def get_responsible_user_label(user):
    if not user:
        return "Не назначен"
    role_name = get_role_label(getattr(getattr(user, "role", None), "name", None))
    status_suffix = "" if user_is_active(user) else " - Неактивен"
    return f"{user.username} ({role_name}){status_suffix}"


def get_home_endpoint_for_user(user=None):
    if user is not None and not user_is_active(user):
        return "logout"
    if user is None and getattr(current_user, "is_authenticated", False) and not user_is_active():
        return "logout"
    if user_has_any_role(ROLE_ADMIN, ROLE_CLERK, user=user):
        return "books"
    if user_has_any_role(ROLE_INSPECTOR, user=user):
        return "inventory_sessions"
    role_holder = user if user is not None else current_user
    if getattr(role_holder, "is_authenticated", False):
        return "logout"
    return "index"


def deny_access(message, fallback_endpoint=None, status_code=403):
    if wants_json_response():
        return jsonify({"success": False, "message": message}), status_code

    flash(message, "warning")
    return redirect(url_for(fallback_endpoint or get_home_endpoint_for_user()))


def role_required(*roles, message=None, fallback_endpoint=None):
    allowed_roles = tuple(normalize_role_name(role) for role in roles if role)

    def decorator(view_func):
        @wraps(view_func)
        def wrapped(*args, **kwargs):
            if not getattr(current_user, "is_authenticated", False):
                return login_manager.unauthorized()
            if user_has_any_role(*allowed_roles):
                return view_func(*args, **kwargs)
            log_action(
                "access_denied",
                entity_type="route",
                entity_id=request.endpoint or view_func.__name__,
                details=(
                    f"Доступ к {request.path} запрещен. "
                    f"Требуемые роли: {', '.join(get_role_label(role) for role in allowed_roles) or 'не указаны'}."
                ),
            )
            return deny_access(
                message or "У вас нет прав для доступа к этому разделу.",
                fallback_endpoint=fallback_endpoint,
            )

        return wrapped

    return decorator


def roles_required(*roles, message=None, fallback_endpoint=None):
    return role_required(*roles, message=message, fallback_endpoint=fallback_endpoint)


class Role(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(50), unique=True, nullable=False)


class User(UserMixin, db.Model):
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(80), unique=True, nullable=False)
    email = db.Column(db.String(120), unique=True, nullable=False)
    password_hash = db.Column(db.String(255), nullable=False)
    active = db.Column(db.Boolean, default=True, nullable=False)
    password_change_required = db.Column(db.Boolean, default=False, nullable=False)
    role_id = db.Column(db.Integer, db.ForeignKey("role.id"))
    role = db.relationship("Role", backref="users")

    @property
    def is_active(self):
        return bool(self.active)


class BibliographicRecord(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    title = db.Column(db.String(200), nullable=False)
    author = db.Column(db.String(200))
    isbn = db.Column(db.String(50), unique=True)
    publisher = db.Column(db.String(200))
    year = db.Column(db.Integer)


class StorageZone(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), unique=True, nullable=False)


class Copy(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    bibliographic_record_id = db.Column(
        db.Integer, db.ForeignKey("bibliographic_record.id"), nullable=False
    )
    rfid_tag = db.Column(db.String(100), unique=True)
    storage_zone_id = db.Column(db.Integer, db.ForeignKey("storage_zone.id"), nullable=False)
    status = db.Column(db.String(30), default="available", nullable=False)
    rented_at = db.Column(db.DateTime)
    expected_return_at = db.Column(db.DateTime)
    returned_at = db.Column(db.DateTime)
    borrower_name = db.Column(db.String(200))

    bibliographic_record = db.relationship("BibliographicRecord", backref="copies")
    storage_zone = db.relationship("StorageZone", backref="copies")


class InventorySession(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(200), nullable=False)
    date = db.Column(db.DateTime, default=datetime.utcnow)
    status = db.Column(db.String(30), default="active", nullable=False)
    storage_zone_id = db.Column(db.Integer, db.ForeignKey("storage_zone.id"), nullable=False)
    responsible_user_id = db.Column(db.Integer, db.ForeignKey("user.id"))
    scan_scope = db.Column(db.String(30), default=SESSION_SCOPE_SINGLE, nullable=False)

    storage_zone = db.relationship("StorageZone", backref="inventory_sessions")
    responsible_user = db.relationship("User", backref="inventory_sessions")


class InspectionResult(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    session_id = db.Column(db.Integer, db.ForeignKey("inventory_session.id"), nullable=False)
    copy_id = db.Column(db.Integer, db.ForeignKey("copy.id"))
    rfid_tag = db.Column(db.String(100))
    status = db.Column(db.String(30), nullable=False)
    timestamp = db.Column(db.DateTime, default=datetime.utcnow)
    book_title = db.Column(db.String(200))
    copy_status = db.Column(db.String(30))
    zone = db.Column(db.String(100))
    expected_title = db.Column(db.String(200))
    expected_zone = db.Column(db.String(100))
    borrower_name = db.Column(db.String(200))
    expected_return_at = db.Column(db.DateTime)
    notes = db.Column(db.Text)

    inventory_session = db.relationship("InventorySession", backref="inspection_results")
    copy = db.relationship("Copy", backref="inspection_results")


class ActivityLog(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey("user.id"))
    username = db.Column(db.String(120), nullable=False, default="Анонимно", index=True)
    role = db.Column(db.String(50), default="", index=True)
    action = db.Column(db.String(100), nullable=False, index=True)
    entity_type = db.Column(db.String(100))
    entity_id = db.Column(db.String(100))
    details = db.Column(db.Text)
    ip_address = db.Column(db.String(100))
    user_agent = db.Column(db.Text)
    created_at = db.Column(db.DateTime, default=datetime.utcnow, nullable=False, index=True)

    user = db.relationship("User", backref="activity_logs")


class Report(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    type = db.Column(db.String(50))
    filename = db.Column(db.String(255))
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    date_from = db.Column(db.String(50))
    date_to = db.Column(db.String(50))


def normalize_copy_status(status):
    key = (status or "available").strip().lower()
    return COPY_STATUS_ALIASES.get(key, "available")


def normalize_result_status(status):
    key = (status or "unknown").strip().lower()
    return RESULT_STATUS_ALIASES.get(key, "unknown")


def normalize_session_scope(scope):
    key = (scope or SESSION_SCOPE_SINGLE).strip().lower()
    if key == SESSION_SCOPE_ALL:
        return SESSION_SCOPE_ALL
    return SESSION_SCOPE_SINGLE


def session_scans_all_zones(session):
    return bool(session and normalize_session_scope(session.scan_scope) == SESSION_SCOPE_ALL)


def get_session_scope_label(session):
    if session_scans_all_zones(session):
        return ALL_ZONES_LABEL
    if session and session.storage_zone:
        return session.storage_zone.name
    return "Зона не выбрана"


def is_seeded_demo_session(session):
    session_name = (getattr(session, "name", None) or "").strip()
    return bool(
        session_name.startswith(SEEDED_SESSION_NAME_PREFIX)
        or session_name.startswith(LEGACY_SEEDED_SESSION_NAME_PREFIX)
    )


def is_copy_overdue(copy):
    return bool(
        copy
        and normalize_copy_status(copy.status) == "rented"
        and copy.expected_return_at
        and copy.expected_return_at < datetime.utcnow()
    )


def result_is_overdue(result):
    if result.copy and is_copy_overdue(result.copy):
        return True
    return bool(
        normalize_result_status(result.status) == "rented_out"
        and result.expected_return_at
        and result.expected_return_at < datetime.utcnow()
    )


def get_book_availability(record):
    counts = {"total": 0, "available": 0, "rented": 0, "lost": 0}
    for copy in record.copies:
        counts["total"] += 1
        counts[normalize_copy_status(copy.status)] += 1
    return counts


def classify_scan_result(session, copy):
    if normalize_copy_status(copy.status) == "rented":
        return "rented_out", "Экземпляр сейчас выдан."
    if session_scans_all_zones(session):
        return "found", "Экземпляр принят в сеанс проверки всех зон."
    if copy.storage_zone_id == session.storage_zone_id:
        return "found", "Экземпляр относится к выбранной зоне."
    return "misplaced", "Экземпляр относится к другой зоне хранения."


def wants_json_response():
    best_match = request.accept_mimetypes.best_match(["application/json", "text/html"])
    return (
        request.is_json
        or request.headers.get("X-Requested-With") == "XMLHttpRequest"
        or best_match == "application/json"
    )


def validate_email_address(email):
    cleaned_email = safe_text(email).strip()
    if not cleaned_email:
        return "Укажите адрес электронной почты."
    if len(cleaned_email) > MAX_EMAIL_LENGTH:
        return f"Адрес электронной почты должен содержать не более {MAX_EMAIL_LENGTH} символов."
    if "@" not in cleaned_email or cleaned_email.startswith("@") or cleaned_email.endswith("@"):
        return "Введите корректный адрес электронной почты."
    return None


def validate_username(username):
    cleaned_username = safe_text(username).strip()
    if not cleaned_username:
        return "Укажите имя пользователя."
    if len(cleaned_username) > MAX_USERNAME_LENGTH:
        return f"Имя пользователя должно содержать не более {MAX_USERNAME_LENGTH} символов."
    return None


def validate_password_policy(password):
    if not password:
        return "Укажите пароль."
    if len(password) < 8:
        return "Пароль должен содержать не менее 8 символов."
    if password.strip().lower() in WEAK_PASSWORD_VALUES:
        return "Выберите более надежный пароль."
    return None


def log_validation_failure(message, entity_type="route", entity_id=None):
    log_action(
        "invalid_form_submission",
        entity_type=entity_type,
        entity_id=entity_id or request.endpoint or request.path,
        details=safe_text(message).strip(),
    )


def log_password_policy_failure(message, entity_type="route", entity_id=None):
    log_action(
        "password_policy_failed",
        entity_type=entity_type,
        entity_id=entity_id or request.endpoint or request.path,
        details=safe_text(message).strip(),
    )


def generate_csrf_token():
    token = flask_session.get("csrf_token")
    if not token:
        token = secrets.token_urlsafe(32)
        flask_session["csrf_token"] = token
    return token


def rotate_csrf_token():
    flask_session["csrf_token"] = secrets.token_urlsafe(32)
    return flask_session["csrf_token"]


def validate_csrf_token(token):
    session_token = flask_session.get("csrf_token")
    if not token or not session_token:
        return False
    return secrets.compare_digest(safe_text(token), safe_text(session_token))


def get_safe_referrer():
    referrer = request.referrer
    if not referrer:
        return None

    referrer_parts = urlparse(referrer)
    current_parts = urlparse(request.host_url)
    if (
        referrer_parts.scheme == current_parts.scheme
        and referrer_parts.netloc == current_parts.netloc
    ):
        return referrer
    return None


def get_csrf_failure_redirect():
    safe_referrer = get_safe_referrer()
    if safe_referrer:
        return safe_referrer
    if request.endpoint in {"login", "register"}:
        return url_for(request.endpoint)
    return url_for(get_home_endpoint_for_user())


def zone_number_from_name(name):
    digits = "".join(character for character in (name or "") if character.isdigit())
    if digits.isdigit():
        number = int(digits)
        if 1 <= number <= len(DEFAULT_ZONES):
            return number
    return None


def get_localized_zone_name(zone_name):
    zone_number = zone_number_from_name(zone_name)
    if zone_number:
        return DEFAULT_ZONES[zone_number - 1]
    return safe_text(zone_name).strip()


def localize_demo_borrower_name(name):
    cleaned_name = safe_text(name).strip()
    if not cleaned_name:
        return None
    if cleaned_name == "Demo Reader":
        return "Демо-читатель"
    if cleaned_name == "Overdue Demo Reader":
        return "Демо-читатель с просрочкой"
    if cleaned_name == "Active Demo Reader":
        return "Активный демо-читатель"

    match = LEGACY_ZONE_READER_PATTERN.match(cleaned_name)
    if match:
        return f"{get_localized_zone_name(match.group('zone'))} - читатель {match.group('number')}"

    return cleaned_name


def localize_demo_book_title(title):
    cleaned_title = safe_text(title).strip()
    if not cleaned_title:
        return ""

    match = LEGACY_COLLECTION_BOOK_PATTERN.match(cleaned_title)
    if match:
        return f"{get_localized_zone_name(match.group('zone'))} - книга коллекции {match.group('number')}"

    match = LEGACY_TEST_BOOK_PATTERN.match(cleaned_title)
    if match:
        return f"{get_localized_zone_name(match.group('zone'))} - тестовая книга {match.group('number')}"

    return cleaned_title


def localize_demo_author(author):
    cleaned_author = safe_text(author).strip()
    if not cleaned_author:
        return ""

    match = LEGACY_ZONE_AUTHOR_PATTERN.match(cleaned_author)
    if match:
        return f"Автор зоны {match.group('zone')} {match.group('number')}"

    match = LEGACY_DEMO_AUTHOR_PATTERN.match(cleaned_author)
    if match:
        return f"Демо-автор {match.group('number')}"

    return cleaned_author


def localize_demo_publisher(publisher):
    cleaned_publisher = safe_text(publisher).strip()
    if not cleaned_publisher:
        return ""

    match = LEGACY_ZONE_PRESS_PATTERN.match(cleaned_publisher)
    if match:
        return f"Издательство {get_localized_zone_name(match.group('zone'))}"

    match = LEGACY_ACADEMIC_DEMO_PRESS_PATTERN.match(cleaned_publisher)
    if match:
        return f"Академическое демо-издательство {match.group('number')}"

    return cleaned_publisher


def format_datetime_value(value):
    if not value:
        return ""
    return value.strftime("%Y-%m-%d %H:%M")


def build_csv_response(filename, headers, rows):
    output = StringIO()
    writer = csv.writer(output)
    writer.writerow(headers)
    writer.writerows(rows)

    return Response(
        output.getvalue(),
        content_type="text/csv; charset=utf-8",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


def safe_text(value):
    if value is None:
        return ""
    return str(value)


def safe_value(value):
    if value is None:
        return ""
    return value


def get_request_value(*keys):
    if not has_request_context():
        return ""

    for key in keys:
        value = request.form.get(key)
        if value:
            return value.strip()

    return ""


def count_active_admins(exclude_user_id=None):
    query = User.query.join(Role).filter(Role.name == ROLE_ADMIN, User.active.is_(True))
    if exclude_user_id is not None:
        query = query.filter(User.id != exclude_user_id)
    return query.count()


def is_last_active_admin(user):
    return bool(
        user
        and user_is_active(user)
        and get_user_role_name(user) == ROLE_ADMIN
        and count_active_admins() <= 1
    )


def get_activity_actor_snapshot():
    user_id = None
    username = ""
    role_name = ""

    if has_request_context() and getattr(current_user, "is_authenticated", False):
        user_id = getattr(current_user, "id", None)
        username = safe_text(getattr(current_user, "username", "")).strip()
        role_name = get_user_role_name(current_user)
    elif has_request_context():
        username = get_request_value("username", "regUsername", "email", "regEmail")
        role_name = normalize_role_name(get_request_value("regRole"))

    return {
        "user_id": user_id,
        "username": username or "Анонимно",
        "role": role_name or "",
    }


def append_critical_activity_line(action, username, details):
    if action not in CRITICAL_ACTIVITY_ACTIONS:
        return

    try:
        timestamp = datetime.utcnow().strftime("%Y-%m-%d %H:%M:%S")
        ip_address = request.remote_addr if has_request_context() else ""
        log_path = os.path.join(app.root_path, "app.log")
        with open(log_path, "a", encoding="utf-8") as handle:
            handle.write(
                f"[{timestamp}] {action} username={username or 'Анонимно'} "
                f"ip={ip_address or '-'} details={safe_text(details).strip() or '-'}\n"
            )
    except Exception:
        pass


def log_action(action, entity_type=None, entity_id=None, details=None):
    actor = get_activity_actor_snapshot()

    try:
        ip_address = request.remote_addr if has_request_context() else None
        user_agent = request.user_agent.string if has_request_context() and request.user_agent else None
        entry = ActivityLog(
            user_id=actor["user_id"],
            username=actor["username"],
            role=actor["role"],
            action=safe_text(action).strip(),
            entity_type=safe_text(entity_type).strip() or None if entity_type is not None else None,
            entity_id=safe_text(entity_id).strip() or None if entity_id is not None else None,
            details=safe_text(details).strip() or None if details is not None else None,
            ip_address=safe_text(ip_address).strip() or None if ip_address is not None else None,
            user_agent=safe_text(user_agent).strip() or None if user_agent is not None else None,
        )
        db.session.add(entry)
        db.session.commit()
        append_critical_activity_line(entry.action, entry.username, entry.details)
    except Exception:
        db.session.rollback()
        append_critical_activity_line(action, actor["username"], details)
        try:
            app.logger.warning("Activity logging failed for action %s", action)
        except Exception:
            pass


def parse_optional_date(value):
    if not value:
        return None

    try:
        return datetime.strptime(value, "%Y-%m-%d")
    except ValueError:
        return None


def get_activity_log_filters():
    page = request.args.get("page", 1, type=int) or 1
    per_page = request.args.get("per_page", 25, type=int) or 25
    per_page = min(max(per_page, 1), 100)

    return {
        "action": request.args.get("action", "").strip(),
        "username": request.args.get("username", "").strip(),
        "date_from": request.args.get("date_from", "").strip(),
        "date_to": request.args.get("date_to", "").strip(),
        "q": request.args.get("q", "").strip(),
        "page": max(page, 1),
        "per_page": per_page,
    }


def apply_activity_log_filters(statement, filters):
    if filters.get("action"):
        statement = statement.where(ActivityLog.action == filters["action"])

    if filters.get("username"):
        username_pattern = f"%{filters['username']}%"
        statement = statement.where(ActivityLog.username.ilike(username_pattern))

    if filters.get("date_from"):
        date_from = parse_optional_date(filters["date_from"])
        if date_from:
            statement = statement.where(ActivityLog.created_at >= date_from)

    if filters.get("date_to"):
        date_to = parse_optional_date(filters["date_to"])
        if date_to:
            statement = statement.where(ActivityLog.created_at < date_to + timedelta(days=1))

    if filters.get("q"):
        pattern = f"%{filters['q']}%"
        statement = statement.where(
            or_(
                ActivityLog.username.ilike(pattern),
                ActivityLog.action.ilike(pattern),
                ActivityLog.details.ilike(pattern),
                ActivityLog.entity_type.ilike(pattern),
                ActivityLog.entity_id.ilike(pattern),
            )
        )

    return statement


def build_activity_log_statement(filters=None):
    statement = db.select(ActivityLog)
    if filters:
        statement = apply_activity_log_filters(statement, filters)
    return statement.order_by(ActivityLog.created_at.desc(), ActivityLog.id.desc())


def get_activity_log_action_options():
    return (
        db.session.execute(
            db.select(ActivityLog.action).distinct().order_by(ActivityLog.action.asc())
        )
        .scalars()
        .all()
    )


def describe_activity_log_filters(filters):
    labels = {
        "action": "действие",
        "username": "пользователь",
        "date_from": "с",
        "date_to": "по",
        "q": "поиск",
    }
    parts = [
        f"{labels[key]}={filters[key]}"
        for key in ("action", "username", "date_from", "date_to", "q")
        if filters.get(key)
    ]
    return ", ".join(parts) if parts else "без фильтров"


def get_zone_description_value(zone):
    return safe_text(
        get_first_present_attribute(zone, "description", "location")
    )


def set_zone_description_value(zone, value):
    cleaned_value = safe_text(value).strip() or None
    for attribute_name in ("description", "location"):
        if hasattr(zone, attribute_name):
            setattr(zone, attribute_name, cleaned_value)
            return True
    return False


def get_all_roles():
    return Role.query.order_by(Role.name.asc()).all()


def validate_password_submission(password, confirm_password, entity_type="route", entity_id=None):
    password_error = validate_password_policy(password)
    if password_error:
        log_password_policy_failure(
            password_error,
            entity_type=entity_type,
            entity_id=entity_id,
        )
        return password_error
    if password != confirm_password:
        return "Пароль и подтверждение не совпадают."
    return None


def get_activity_log_stats_data():
    now = datetime.utcnow()
    last_24_hours = now - timedelta(hours=24)
    last_7_days = now - timedelta(days=7)
    action_count = func.count(ActivityLog.id).label("count")
    username_count = func.count(ActivityLog.id).label("count")

    top_actions = db.session.execute(
        db.select(ActivityLog.action, action_count)
        .group_by(ActivityLog.action)
        .order_by(action_count.desc(), ActivityLog.action.asc())
        .limit(10)
    ).all()
    top_users = db.session.execute(
        db.select(ActivityLog.username, username_count)
        .group_by(ActivityLog.username)
        .order_by(username_count.desc(), ActivityLog.username.asc())
        .limit(10)
    ).all()
    recent_critical_events = (
        db.session.execute(
            db.select(ActivityLog)
            .where(ActivityLog.action.in_(sorted(CRITICAL_ACTIVITY_ACTIONS)))
            .order_by(ActivityLog.created_at.desc(), ActivityLog.id.desc())
            .limit(20)
        )
        .scalars()
        .all()
    )

    return {
        "total_logs": ActivityLog.query.count(),
        "logs_last_24_hours": ActivityLog.query.filter(ActivityLog.created_at >= last_24_hours).count(),
        "logs_last_7_days": ActivityLog.query.filter(ActivityLog.created_at >= last_7_days).count(),
        "top_actions": top_actions,
        "top_users": top_users,
        "recent_critical_events": recent_critical_events,
    }


def get_first_present_attribute(obj, *attribute_names):
    if obj is None:
        return None

    for attribute_name in attribute_names:
        if hasattr(obj, attribute_name):
            value = getattr(obj, attribute_name)
            if value is not None:
                return value

    return None


def get_session_start_datetime(session):
    return get_first_present_attribute(session, "date", "start_date", "started_at", "created_at")


def get_session_end_datetime(session):
    return get_first_present_attribute(
        session,
        "end_date",
        "ended_at",
        "completed_at",
        "finished_at",
        "closed_at",
    )


def get_session_responsible_employee(session):
    responsible_user = getattr(session, "responsible_user", None) if session else None
    if not responsible_user:
        return ""
    return get_responsible_user_label(responsible_user)


def get_result_record(result):
    copy = getattr(result, "copy", None)
    return getattr(copy, "bibliographic_record", None) if copy else None


def get_result_rfid(result):
    return safe_text(
        get_first_present_attribute(
            result,
            "rfid_tag",
            "scanned_rfid",
            "scanned_rfid_tag",
            "rfid",
        )
        or get_first_present_attribute(getattr(result, "copy", None), "rfid_tag", "rfid")
    )


def get_result_title(result):
    record = get_result_record(result)
    return safe_text(
        get_first_present_attribute(result, "book_title", "expected_title", "title")
        or get_first_present_attribute(record, "title")
    )


def get_result_author(result):
    return safe_text(get_first_present_attribute(get_result_record(result), "author"))


def get_result_expected_zone(result):
    copy = getattr(result, "copy", None)
    storage_zone = getattr(copy, "storage_zone", None) if copy else None
    return safe_text(
        get_first_present_attribute(result, "expected_zone")
        or get_first_present_attribute(storage_zone, "name")
    )


def get_result_session_zone(result):
    session = getattr(result, "inventory_session", None)
    return safe_text(
        get_first_present_attribute(result, "zone", "scanned_zone", "session_zone")
        or (get_session_scope_label(session) if session else None)
    )


def get_result_borrower_name(result):
    copy = getattr(result, "copy", None)
    return safe_text(
        get_first_present_attribute(result, "borrower_name")
        or get_first_present_attribute(copy, "borrower_name")
    )


def get_result_expected_return_at(result):
    copy = getattr(result, "copy", None)
    return get_first_present_attribute(result, "expected_return_at") or get_first_present_attribute(
        copy,
        "expected_return_at",
    )


def get_result_checked_at(result):
    return get_first_present_attribute(result, "timestamp", "checked_at", "created_at")


def format_result_status_label(status):
    return get_result_status_label(status)


def style_header_row(worksheet, row_number=1):
    bold_font = Font(bold=True)
    for cell in worksheet[row_number]:
        cell.font = bold_font


def style_first_column(worksheet, start_row=2):
    bold_font = Font(bold=True)
    for row_number in range(start_row, worksheet.max_row + 1):
        worksheet.cell(row=row_number, column=1).font = bold_font


def autosize_worksheet_columns(worksheet, min_width=12, max_width=40):
    for column_cells in worksheet.columns:
        max_length = 0
        for cell in column_cells:
            cell_value = "" if cell.value is None else str(cell.value)
            max_length = max(max_length, len(cell_value))

        column_letter = get_column_letter(column_cells[0].column)
        worksheet.column_dimensions[column_letter].width = max(
            min_width,
            min(max_length + 2, max_width),
        )


def write_table_sheet(worksheet, headers, rows, freeze_top_row=False):
    worksheet.append(headers)
    for row in rows:
        worksheet.append(row)

    style_header_row(worksheet)
    if freeze_top_row:
        worksheet.freeze_panes = "A2"
    autosize_worksheet_columns(worksheet)


def build_workbook_response(workbook, download_name):
    output = BytesIO()
    workbook.save(output)
    output.seek(0)
    return send_file(
        output,
        mimetype=XLSX_MIME_TYPE,
        as_attachment=True,
        download_name=download_name,
    )


def get_pdf_font_name():
    global pdf_export_font_name
    if pdf_export_font_name:
        return pdf_export_font_name

    for font_path in PDF_FONT_CANDIDATE_PATHS:
        try:
            if not os.path.exists(font_path):
                continue

            base_name = os.path.splitext(os.path.basename(font_path))[0]
            safe_base_name = "".join(character for character in base_name if character.isalnum()) or "Default"
            font_name = f"InventoryPdfFont{safe_base_name}"
            font = TTFont(font_name, font_path)
            if not pdf_font_supports_text(font, "Инвентаризация библиотеки"):
                app.logger.warning("Skipping PDF font without Cyrillic support: %s", font_path)
                continue
            pdfmetrics.registerFont(font)
            pdf_export_font_name = font_name
            return pdf_export_font_name
        except Exception:
            continue

    app.logger.warning(
        "No Cyrillic-capable TrueType font was found for PDF export. "
        "Falling back to Helvetica; Cyrillic text may not render correctly."
    )
    pdf_export_font_name = "Helvetica"
    return pdf_export_font_name


def pdf_font_supports_text(font, text_value):
    char_to_glyph = getattr(getattr(font, "face", None), "charToGlyph", None)
    if not char_to_glyph:
        return False
    return all((ord(character) in char_to_glyph) for character in text_value if not character.isspace())


def build_pdf_styles(font_name):
    sample_styles = getSampleStyleSheet()
    return {
        "title": ParagraphStyle(
            "InventoryPdfTitle",
            parent=sample_styles["Title"],
            fontName=font_name,
            fontSize=18,
            leading=22,
            spaceAfter=12,
        ),
        "section": ParagraphStyle(
            "InventoryPdfSection",
            parent=sample_styles["Heading2"],
            fontName=font_name,
            fontSize=12,
            leading=15,
            spaceBefore=4,
            spaceAfter=8,
        ),
        "body": ParagraphStyle(
            "InventoryPdfBody",
            parent=sample_styles["BodyText"],
            fontName=font_name,
            fontSize=9,
            leading=11,
            spaceAfter=6,
        ),
        "note": ParagraphStyle(
            "InventoryPdfNote",
            parent=sample_styles["BodyText"],
            fontName=font_name,
            fontSize=8,
            leading=10,
            spaceAfter=6,
        ),
        "header_cell": ParagraphStyle(
            "InventoryPdfHeaderCell",
            parent=sample_styles["BodyText"],
            fontName=font_name,
            fontSize=7.5,
            leading=9,
        ),
        "cell": ParagraphStyle(
            "InventoryPdfCell",
            parent=sample_styles["BodyText"],
            fontName=font_name,
            fontSize=7,
            leading=9,
        ),
    }


def build_pdf_response(buffer, download_name):
    buffer.seek(0)
    return send_file(
        buffer,
        mimetype=PDF_MIME_TYPE,
        as_attachment=True,
        download_name=download_name,
    )


def build_pdf_cell(value, style):
    text_value = safe_text(value).strip()
    if not text_value:
        text_value = " "
    return Paragraph(escape(text_value).replace("\n", "<br/>"), style)


def scale_pdf_column_widths(available_width, relative_widths):
    total = sum(relative_widths)
    if total <= 0:
        return None
    return [available_width * (width / total) for width in relative_widths]


def build_pdf_table(data_rows, available_width, styles, column_widths=None, repeat_rows=1, long_table=False):
    table_class = LongTable if long_table else Table
    table = table_class(
        data_rows,
        colWidths=column_widths,
        repeatRows=repeat_rows,
        hAlign="LEFT",
    )
    table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.lightgrey),
                ("TEXTCOLOR", (0, 0), (-1, -1), colors.black),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ]
        )
    )
    return table


def build_pdf_key_value_table(rows, available_width, styles):
    table_rows = [[build_pdf_cell("Поле", styles["header_cell"]), build_pdf_cell("Значение", styles["header_cell"])]]
    for label, value in rows:
        table_rows.append([build_pdf_cell(label, styles["cell"]), build_pdf_cell(value, styles["cell"])])
    return build_pdf_table(
        table_rows,
        available_width,
        styles,
        column_widths=[available_width * 0.28, available_width * 0.72],
    )


def build_pdf_session_result_rows(results):
    rows = []
    for result in results:
        rows.append(
            [
                format_result_status_label(getattr(result, "status", None)),
                get_result_rfid(result),
                safe_value(getattr(result, "copy_id", None)),
                get_result_title(result),
                get_result_expected_zone(result),
                get_result_session_zone(result),
                get_result_borrower_name(result),
                format_datetime_value(get_result_expected_return_at(result)),
                format_boolean_label(result_is_overdue(result)),
                format_datetime_value(get_result_checked_at(result)),
            ]
        )
    return rows


def build_pdf_session_rows(sessions):
    rows = []
    for session in sessions:
        rows.append(
            [
                safe_value(getattr(session, "id", None)),
                safe_text(getattr(session, "name", None)),
                get_session_scope_label(session),
                get_session_responsible_employee(session),
                get_session_status_label(getattr(session, "status", None)),
                format_datetime_value(get_session_start_datetime(session)),
                format_datetime_value(get_session_end_datetime(session)),
                safe_value(len(getattr(session, "inspection_results", []) or [])),
            ]
        )
    return rows


def build_pdf_discrepancy_rows(results):
    rows = []
    for result in results:
        session = getattr(result, "inventory_session", None)
        rows.append(
            [
                safe_text(
                    f"#{getattr(result, 'session_id', '')} {safe_text(getattr(session, 'name', None)).strip()}".strip()
                ),
                format_result_status_label(getattr(result, "status", None)),
                get_result_rfid(result),
                safe_value(getattr(result, "copy_id", None)),
                get_result_title(result),
                get_result_expected_zone(result),
                get_result_session_zone(result),
                format_datetime_value(get_result_checked_at(result)),
            ]
        )
    return rows


def build_pdf_global_summary_rows(sessions, results, copies):
    rows = build_summary_counter_rows(sessions, results, copies)
    rows.append(["Просроченные выданные экземпляры", sum(1 for copy in copies if is_copy_overdue(copy))])
    return rows


def create_session_export_pdf(session):
    ordered_results = sorted(
        session.inspection_results,
        key=lambda result: get_result_checked_at(result) or datetime.min,
        reverse=True,
    )
    grouped_results = build_grouped_results(session)
    summary = build_session_summary(session, grouped_results)
    buffer = BytesIO()
    document = SimpleDocTemplate(
        buffer,
        pagesize=landscape(letter),
        leftMargin=0.5 * inch,
        rightMargin=0.5 * inch,
        topMargin=0.5 * inch,
        bottomMargin=0.5 * inch,
    )
    styles = build_pdf_styles(get_pdf_font_name())
    flowables = [
        Paragraph("Отчет по сеансу инвентаризации библиотеки", styles["title"]),
        Paragraph("Данные сеанса", styles["section"]),
        build_pdf_key_value_table(
            [
                ["ID сеанса", safe_value(getattr(session, "id", None))],
                ["Название сеанса", safe_text(getattr(session, "name", None))],
                ["Область / зона", get_session_scope_label(session)],
                ["Ответственный сотрудник", get_session_responsible_employee(session)],
                ["Статус", get_session_status_label(getattr(session, "status", None))],
                ["Дата начала", format_datetime_value(get_session_start_datetime(session))],
                ["Дата завершения", format_datetime_value(get_session_end_datetime(session))],
            ],
            document.width,
            styles,
        ),
        Spacer(1, 0.16 * inch),
        Paragraph("Сводные показатели", styles["section"]),
        build_pdf_key_value_table(
            [
                ["Всего результатов", safe_value(summary.get("total_recorded", 0))],
                ["Найдено", safe_value(summary.get("found", 0))],
                ["Отсутствует", safe_value(summary.get("missing", 0))],
                ["Не на месте", safe_value(summary.get("misplaced", 0))],
                ["Неизвестно", safe_value(summary.get("unknown", 0))],
                ["Выдано", safe_value(summary.get("rented_out", 0))],
                ["Просрочено", safe_value(summary.get("overdue_rented_items", 0))],
            ],
            document.width,
            styles,
        ),
        Spacer(1, 0.16 * inch),
        Paragraph("Результаты проверки", styles["section"]),
    ]

    if ordered_results:
        session_result_rows = build_pdf_session_result_rows(ordered_results)
        table_rows = [
            [build_pdf_cell(header, styles["header_cell"]) for header in [
                "Статус",
                "RFID",
                "ID экземпляра",
                "Название книги",
                "Ожидаемая зона",
                "Зона сеанса",
                "Читатель",
                "Дата возврата",
                "Просрочено",
                "Проверено",
            ]]
        ]
        for row in session_result_rows:
            table_rows.append([build_pdf_cell(value, styles["cell"]) for value in row])

        flowables.append(
            build_pdf_table(
                table_rows,
                document.width,
                styles,
                column_widths=scale_pdf_column_widths(
                    document.width,
                    [1.0, 1.35, 0.75, 2.1, 1.2, 1.2, 1.15, 1.1, 0.8, 1.25],
                ),
                repeat_rows=1,
                long_table=True,
            )
        )
    else:
        flowables.append(
            Paragraph("Для этого сеанса результаты проверки еще не сохранены.", styles["body"])
        )

    document.build(flowables)
    buffer.seek(0)
    return buffer


def create_all_results_export_pdf():
    sessions = (
        InventorySession.query.options(
            selectinload(InventorySession.storage_zone),
            selectinload(InventorySession.responsible_user).selectinload(User.role),
            selectinload(InventorySession.inspection_results),
        )
        .order_by(InventorySession.date.desc(), InventorySession.id.desc())
        .all()
    )
    results = (
        InspectionResult.query.options(
            selectinload(InspectionResult.inventory_session).selectinload(
                InventorySession.storage_zone
            ),
            selectinload(InspectionResult.inventory_session)
            .selectinload(InventorySession.responsible_user)
            .selectinload(User.role),
            selectinload(InspectionResult.copy).selectinload(Copy.bibliographic_record),
            selectinload(InspectionResult.copy).selectinload(Copy.storage_zone),
        )
        .order_by(InspectionResult.timestamp.desc(), InspectionResult.id.desc())
        .all()
    )
    copies = Copy.query.options(selectinload(Copy.storage_zone)).all()
    discrepancy_results = [
        result
        for result in results
        if normalize_result_status(getattr(result, "status", None)) in RESULT_DISCREPANCY_STATUSES
    ]
    discrepancy_rows = build_pdf_discrepancy_rows(discrepancy_results[:200])

    buffer = BytesIO()
    document = SimpleDocTemplate(
        buffer,
        pagesize=landscape(letter),
        leftMargin=0.5 * inch,
        rightMargin=0.5 * inch,
        topMargin=0.5 * inch,
        bottomMargin=0.5 * inch,
    )
    styles = build_pdf_styles(get_pdf_font_name())
    flowables = [
        Paragraph("Сводный отчет по инвентаризации библиотеки", styles["title"]),
        Paragraph("Общие показатели", styles["section"]),
        build_pdf_key_value_table(build_pdf_global_summary_rows(sessions, results, copies), document.width, styles),
        Spacer(1, 0.16 * inch),
        Paragraph("Сеансы", styles["section"]),
    ]

    session_rows = build_pdf_session_rows(sessions)
    if session_rows:
        session_table_rows = [
            [build_pdf_cell(header, styles["header_cell"]) for header in [
                "ID",
                "Название",
                "Область / зона",
                "Ответственный",
                "Статус",
                "Дата начала",
                "Дата завершения",
                "Результаты",
            ]]
        ]
        for row in session_rows:
            session_table_rows.append([build_pdf_cell(value, styles["cell"]) for value in row])

        flowables.append(
            build_pdf_table(
                session_table_rows,
                document.width,
                styles,
                column_widths=scale_pdf_column_widths(
                    document.width,
                    [0.6, 2.1, 1.4, 1.9, 0.9, 1.2, 1.2, 0.7],
                ),
                repeat_rows=1,
                long_table=True,
            )
        )
    else:
        flowables.append(Paragraph("Сеансы инвентаризации отсутствуют.", styles["body"]))

    flowables.extend([Spacer(1, 0.16 * inch), Paragraph("Расхождения", styles["section"])])

    if len(discrepancy_results) > 200:
        flowables.append(Paragraph("Показаны первые 200 записей о расхождениях.", styles["note"]))

    if discrepancy_rows:
        discrepancy_table_rows = [
            [build_pdf_cell(header, styles["header_cell"]) for header in [
                "Сеанс",
                "Статус",
                "RFID",
                "ID экземпляра",
                "Название книги",
                "Ожидаемая зона",
                "Зона сеанса",
                "Проверено",
            ]]
        ]
        for row in discrepancy_rows:
            discrepancy_table_rows.append([build_pdf_cell(value, styles["cell"]) for value in row])

        flowables.append(
            build_pdf_table(
                discrepancy_table_rows,
                document.width,
                styles,
                column_widths=scale_pdf_column_widths(
                    document.width,
                    [1.7, 0.9, 1.35, 0.75, 2.2, 1.2, 1.2, 1.2],
                ),
                repeat_rows=1,
                long_table=True,
            )
        )
    else:
        flowables.append(Paragraph("Записи о расхождениях отсутствуют.", styles["body"]))

    document.build(flowables)
    buffer.seek(0)
    return buffer


def build_session_summary_sheet_rows(session, summary):
    return [
        ["ID сеанса", safe_value(getattr(session, "id", None))],
        ["Название сеанса", safe_text(getattr(session, "name", None))],
        ["Область / зона", get_session_scope_label(session)],
        ["Ответственный сотрудник", get_session_responsible_employee(session)],
        ["Статус", get_session_status_label(getattr(session, "status", None))],
        ["Дата начала", format_datetime_value(get_session_start_datetime(session))],
        ["Дата завершения", format_datetime_value(get_session_end_datetime(session))],
        ["Всего результатов", safe_value(summary.get("total_recorded", 0))],
        ["Найдено", safe_value(summary.get("found", 0))],
        ["Отсутствует", safe_value(summary.get("missing", 0))],
        ["Не на месте", safe_value(summary.get("misplaced", 0))],
        ["Неизвестно", safe_value(summary.get("unknown", 0))],
        ["Выдано", safe_value(summary.get("rented_out", 0))],
        ["Просрочено", safe_value(summary.get("overdue_rented_items", 0))],
    ]


def build_session_inspection_result_rows(results):
    rows = []
    for result in results:
        rows.append(
            [
                safe_value(getattr(result, "id", None)),
                get_result_status_label(getattr(result, "status", None)),
                get_result_rfid(result),
                safe_value(getattr(result, "copy_id", None)),
                get_result_title(result),
                get_result_author(result),
                get_result_expected_zone(result),
                get_result_session_zone(result),
                get_result_borrower_name(result),
                format_datetime_value(get_result_expected_return_at(result)),
                format_boolean_label(result_is_overdue(result)),
                safe_text(get_first_present_attribute(result, "notes", "comment")),
                format_datetime_value(get_result_checked_at(result)),
            ]
        )
    return rows


def create_session_export_workbook(session):
    ordered_results = sorted(
        session.inspection_results,
        key=lambda result: get_result_checked_at(result) or datetime.min,
        reverse=True,
    )
    grouped_results = build_grouped_results(session)
    summary = build_session_summary(session, grouped_results)

    workbook = Workbook()

    summary_sheet = workbook.active
    summary_sheet.title = "Сводка"
    summary_sheet.append(["Поле", "Значение"])
    for row in build_session_summary_sheet_rows(session, summary):
        summary_sheet.append(row)
    style_header_row(summary_sheet)
    style_first_column(summary_sheet)
    autosize_worksheet_columns(summary_sheet)

    results_sheet = workbook.create_sheet("Результаты проверки")
    write_table_sheet(
        results_sheet,
        [
            "ID результата",
            "Статус",
            "RFID / считанный RFID",
            "ID экземпляра",
            "Название книги",
            "Автор",
            "Ожидаемая зона",
            "Зона сеанса / зона сканирования",
            "Имя читателя",
            "Ожидаемая дата возврата",
            "Просрочено",
            "Заметки / комментарий",
            "Проверено",
        ],
        build_session_inspection_result_rows(ordered_results),
        freeze_top_row=True,
    )

    return workbook


def build_all_session_rows(sessions):
    rows = []
    for session in sessions:
        summary = build_session_summary(session, build_grouped_results(session))
        rows.append(
            [
                safe_value(getattr(session, "id", None)),
                safe_text(getattr(session, "name", None)),
                get_session_scope_label(session),
                get_session_responsible_employee(session),
                get_session_status_label(getattr(session, "status", None)),
                format_datetime_value(get_session_start_datetime(session)),
                format_datetime_value(get_session_end_datetime(session)),
                safe_value(summary.get("total_recorded", 0)),
                safe_value(summary.get("found", 0)),
                safe_value(summary.get("missing", 0)),
                safe_value(summary.get("misplaced", 0)),
                safe_value(summary.get("unknown", 0)),
                safe_value(summary.get("rented_out", 0)),
            ]
        )
    return rows


def build_all_inspection_result_rows(results):
    rows = []
    for result in results:
        session = getattr(result, "inventory_session", None)
        rows.append(
            [
                safe_value(getattr(result, "id", None)),
                safe_value(getattr(result, "session_id", None)),
                safe_text(getattr(session, "name", None)),
                get_result_status_label(getattr(result, "status", None)),
                get_result_rfid(result),
                safe_value(getattr(result, "copy_id", None)),
                get_result_title(result),
                get_result_author(result),
                get_result_expected_zone(result),
                get_result_session_zone(result),
                get_result_borrower_name(result),
                format_datetime_value(get_result_expected_return_at(result)),
                format_boolean_label(result_is_overdue(result)),
                safe_text(get_first_present_attribute(result, "notes", "comment")),
                format_datetime_value(get_result_checked_at(result)),
            ]
        )
    return rows


def build_summary_counter_rows(sessions, results, copies):
    result_status_counts = {
        "found": 0,
        "missing": 0,
        "misplaced": 0,
        "unknown": 0,
        "rented_out": 0,
    }
    for result in results:
        normalized_status = normalize_result_status(getattr(result, "status", None))
        result_status_counts[normalized_status] = result_status_counts.get(normalized_status, 0) + 1

    copy_status_counts = {"available": 0, "rented": 0, "lost": 0}
    for copy in copies:
        normalized_status = normalize_copy_status(getattr(copy, "status", None))
        copy_status_counts[normalized_status] = copy_status_counts.get(normalized_status, 0) + 1

    active_sessions = sum(1 for session in sessions if safe_text(getattr(session, "status", None)).lower() == "active")
    completed_sessions = sum(
        1 for session in sessions if safe_text(getattr(session, "status", None)).lower() == "completed"
    )

    return [
        ["Всего сеансов", len(sessions)],
        ["Активные сеансы", active_sessions],
        ["Завершенные сеансы", completed_sessions],
        ["Всего результатов проверки", len(results)],
        ["Найдено", result_status_counts["found"]],
        ["Отсутствует", result_status_counts["missing"]],
        ["Не на месте", result_status_counts["misplaced"]],
        ["Неизвестно", result_status_counts["unknown"]],
        ["Выдано", result_status_counts["rented_out"]],
        ["Всего экземпляров", len(copies)],
        ["В наличии", copy_status_counts["available"]],
        ["Выдано", copy_status_counts["rented"]],
        ["Утеряно", copy_status_counts["lost"]],
    ]


def create_all_results_export_workbook():
    sessions = (
        InventorySession.query.options(
            selectinload(InventorySession.storage_zone),
            selectinload(InventorySession.responsible_user).selectinload(User.role),
            selectinload(InventorySession.inspection_results),
        )
        .order_by(InventorySession.date.desc(), InventorySession.id.desc())
        .all()
    )
    results = (
        InspectionResult.query.options(
            selectinload(InspectionResult.inventory_session).selectinload(
                InventorySession.storage_zone
            ),
            selectinload(InspectionResult.inventory_session)
            .selectinload(InventorySession.responsible_user)
            .selectinload(User.role),
            selectinload(InspectionResult.copy).selectinload(Copy.bibliographic_record),
            selectinload(InspectionResult.copy).selectinload(Copy.storage_zone),
        )
        .order_by(InspectionResult.timestamp.desc(), InspectionResult.id.desc())
        .all()
    )
    copies = Copy.query.all()

    workbook = Workbook()

    sessions_sheet = workbook.active
    sessions_sheet.title = "Сеансы"
    write_table_sheet(
        sessions_sheet,
        [
            "ID сеанса",
            "Название",
            "Область / зона",
            "Ответственный сотрудник",
            "Статус",
            "Дата начала",
            "Дата завершения",
            "Всего результатов",
            "Найдено",
            "Отсутствует",
            "Не на месте",
            "Неизвестно",
            "Выдано",
        ],
        build_all_session_rows(sessions),
        freeze_top_row=True,
    )

    results_sheet = workbook.create_sheet("Результаты проверки")
    write_table_sheet(
        results_sheet,
        [
            "ID результата",
            "ID сеанса",
            "Название сеанса",
            "Статус",
            "RFID / считанный RFID",
            "ID экземпляра",
            "Название книги",
            "Автор",
            "Ожидаемая зона",
            "Зона сеанса",
            "Имя читателя",
            "Ожидаемая дата возврата",
            "Просрочено",
            "Заметки / комментарий",
            "Проверено",
        ],
        build_all_inspection_result_rows(results),
        freeze_top_row=True,
    )

    counters_sheet = workbook.create_sheet("Сводные показатели")
    counters_sheet.append(["Показатель", "Значение"])
    for row in build_summary_counter_rows(sessions, results, copies):
        counters_sheet.append(row)
    style_header_row(counters_sheet)
    style_first_column(counters_sheet)
    autosize_worksheet_columns(counters_sheet)

    return workbook


def get_inventory_staff_users():
    return (
        User.query.join(Role)
        .options(selectinload(User.role))
        .filter(Role.name.in_(INVENTORY_STAFF_ROLES), User.active.is_(True))
        .order_by(User.username.asc())
        .all()
    )


def add_column_if_missing(table_name, column_name, definition):
    existing_columns = {
        column["name"] for column in inspect(db.engine).get_columns(table_name)
    }
    if column_name not in existing_columns:
        db.session.execute(
            text(f"ALTER TABLE {table_name} ADD COLUMN {column_name} {definition}")
        )
        db.session.commit()


def ensure_schema():
    db.create_all()
    add_column_if_missing("user", "active", "BOOLEAN DEFAULT 1")
    add_column_if_missing("user", "password_change_required", "BOOLEAN DEFAULT 0")
    add_column_if_missing("copy", "rented_at", "DATETIME")
    add_column_if_missing("copy", "expected_return_at", "DATETIME")
    add_column_if_missing("copy", "returned_at", "DATETIME")
    add_column_if_missing("copy", "borrower_name", "VARCHAR(200)")
    add_column_if_missing("inventory_session", "storage_zone_id", "INTEGER")
    add_column_if_missing("inventory_session", "responsible_user_id", "INTEGER")
    add_column_if_missing(
        "inventory_session",
        "scan_scope",
        f"VARCHAR(30) DEFAULT '{SESSION_SCOPE_SINGLE}'",
    )
    add_column_if_missing("inspection_result", "expected_zone", "VARCHAR(100)")
    add_column_if_missing("inspection_result", "borrower_name", "VARCHAR(200)")
    add_column_if_missing("inspection_result", "expected_return_at", "DATETIME")
    add_column_if_missing("inspection_result", "notes", "TEXT")


def ensure_roles():
    for role_name in ("admin", "librarian", "inspector"):
        if not Role.query.filter_by(name=role_name).first():
            db.session.add(Role(name=role_name))
    db.session.commit()


def ensure_admin_user():
    admin_role = Role.query.filter_by(name=ROLE_ADMIN).first()
    if not admin_role:
        return

    existing_admin = (
        User.query.join(Role)
        .filter(Role.name == ROLE_ADMIN)
        .order_by(User.id.asc())
        .first()
    )
    if existing_admin:
        return

    db.session.add(
        User(
            username=app.config["SEEDED_ADMIN_USERNAME"],
            email=app.config["SEEDED_ADMIN_EMAIL"],
            password_hash=generate_password_hash(app.config["SEEDED_ADMIN_PASSWORD"]),
            role=admin_role,
            active=True,
            password_change_required=app.config["USING_DEMO_ADMIN_CREDENTIALS"],
        )
    )
    db.session.commit()


def sync_primary_admin_password_change_requirement():
    primary_admin = get_primary_admin_user()
    if not primary_admin:
        return

    requires_password_change = bool(
        app.config["USING_DEMO_ADMIN_CREDENTIALS"]
        and check_password_hash(primary_admin.password_hash, app.config["SEEDED_ADMIN_PASSWORD"])
    )
    if bool(getattr(primary_admin, "password_change_required", False)) == requires_password_change:
        return

    primary_admin.password_change_required = requires_password_change
    db.session.commit()


def ensure_default_zones():
    zones = StorageZone.query.order_by(StorageZone.id.asc()).all()
    canonical_zones = {}
    used_zone_ids = set()

    for zone in zones:
        if zone.name in DEFAULT_ZONES and zone.name not in canonical_zones:
            canonical_zones[zone.name] = zone
            used_zone_ids.add(zone.id)

    for index, name in enumerate(DEFAULT_ZONES, start=1):
        if name in canonical_zones:
            continue

        match = next(
            (
                zone
                for zone in zones
                if zone.id not in used_zone_ids and zone_number_from_name(zone.name) == index
            ),
            None,
        )

        if match:
            match.name = name
            canonical_zones[name] = match
            used_zone_ids.add(match.id)
            continue

        zone = StorageZone(name=name)
        db.session.add(zone)
        db.session.flush()
        zones.append(zone)
        canonical_zones[name] = zone
        used_zone_ids.add(zone.id)

    db.session.commit()
    return [canonical_zones[name] for name in DEFAULT_ZONES]


def normalize_existing_data(default_zone, default_user=None):
    changed = False

    for user in User.query.all():
        if getattr(user, "active", None) is None:
            user.active = True
            changed = True

    for record in BibliographicRecord.query.all():
        localized_title = localize_demo_book_title(record.title)
        localized_author = localize_demo_author(record.author)
        localized_publisher = localize_demo_publisher(record.publisher)

        if record.title != localized_title:
            record.title = localized_title
            changed = True
        if record.author != localized_author:
            record.author = localized_author
            changed = True
        if record.publisher != localized_publisher:
            record.publisher = localized_publisher
            changed = True

    for copy in Copy.query.all():
        normalized_status = normalize_copy_status(copy.status)
        if copy.status != normalized_status:
            copy.status = normalized_status
            changed = True

        if not copy.storage_zone_id:
            copy.storage_zone_id = default_zone.id
            changed = True

        if normalized_status == "rented":
            if not copy.rented_at:
                copy.rented_at = datetime.utcnow() - timedelta(days=7)
                changed = True
            if not copy.expected_return_at:
                copy.expected_return_at = copy.rented_at + timedelta(days=30)
                changed = True
            localized_borrower_name = localize_demo_borrower_name(copy.borrower_name)
            if localized_borrower_name != copy.borrower_name:
                copy.borrower_name = localized_borrower_name
                changed = True
            if not copy.borrower_name:
                copy.borrower_name = "Демо-читатель"
                changed = True
            if copy.returned_at is not None:
                copy.returned_at = None
                changed = True
        else:
            if copy.borrower_name is not None:
                copy.borrower_name = None
                changed = True
            if copy.rented_at is not None:
                copy.rented_at = None
                changed = True
            if copy.expected_return_at is not None:
                copy.expected_return_at = None
                changed = True

    for session in InventorySession.query.all():
        normalized_status = "completed" if (session.status or "").lower() == "completed" else "active"
        if session.status != normalized_status:
            session.status = normalized_status
            changed = True
        if not session.storage_zone_id:
            session.storage_zone_id = default_zone.id
            changed = True
        normalized_scope = normalize_session_scope(session.scan_scope)
        if session.scan_scope != normalized_scope:
            session.scan_scope = normalized_scope
            changed = True
        if not session.responsible_user_id and default_user:
            session.responsible_user_id = default_user.id
            changed = True

    for result in InspectionResult.query.options(
        selectinload(InspectionResult.copy),
        selectinload(InspectionResult.inventory_session).selectinload(
            InventorySession.storage_zone
        ),
    ).all():
        normalized_status = normalize_result_status(result.status)
        if result.status != normalized_status:
            result.status = normalized_status
            changed = True

        if result.copy:
            if result.copy.bibliographic_record and result.book_title != result.copy.bibliographic_record.title:
                result.book_title = result.copy.bibliographic_record.title
                changed = True
            if (
                result.copy.bibliographic_record
                and result.expected_title != result.copy.bibliographic_record.title
            ):
                result.expected_title = result.copy.bibliographic_record.title
                changed = True
            if result.copy.storage_zone and result.expected_zone != result.copy.storage_zone.name:
                result.expected_zone = result.copy.storage_zone.name
                changed = True
            if not result.copy_status:
                result.copy_status = normalize_copy_status(result.copy.status)
                changed = True
            if result.borrower_name != result.copy.borrower_name:
                result.borrower_name = result.copy.borrower_name
                changed = True
            if not result.expected_return_at and result.copy.expected_return_at:
                result.expected_return_at = result.copy.expected_return_at
                changed = True

        if (
            not result.zone
            and result.inventory_session
        ):
            result.zone = get_session_scope_label(result.inventory_session)
            changed = True

    if changed:
        db.session.commit()


def ensure_record(title, author, isbn, publisher, year):
    record = BibliographicRecord.query.filter_by(isbn=isbn).first()
    if not record:
        record = BibliographicRecord(isbn=isbn)
        db.session.add(record)
    record.title = title
    record.author = author
    record.publisher = publisher
    record.year = year
    return record


def ensure_copy(
    record,
    zone,
    rfid_tag,
    status="available",
    borrower_name=None,
    rented_at=None,
    expected_return_at=None,
):
    copy = Copy.query.filter_by(rfid_tag=rfid_tag).first()
    if not copy:
        copy = Copy(rfid_tag=rfid_tag)
        db.session.add(copy)

    copy.bibliographic_record = record
    copy.storage_zone = zone
    copy.status = status

    if status == "rented":
        copy.borrower_name = borrower_name or "Демо-читатель"
        copy.rented_at = rented_at or datetime.utcnow()
        copy.expected_return_at = expected_return_at or (copy.rented_at + timedelta(days=30))
        copy.returned_at = None
    else:
        copy.borrower_name = None
        copy.rented_at = None
        copy.expected_return_at = None
        copy.returned_at = None

    return copy


def ensure_demo_circulation_examples():
    all_copies = Copy.query.order_by(Copy.id.asc()).all()
    active_rented = [copy for copy in all_copies if normalize_copy_status(copy.status) == "rented"]
    overdue_copies = [copy for copy in active_rented if is_copy_overdue(copy)]
    current_rented = [copy for copy in active_rented if not is_copy_overdue(copy)]
    available_copies = [copy for copy in all_copies if normalize_copy_status(copy.status) == "available"]
    now = datetime.utcnow()
    changed = False

    if not overdue_copies and available_copies:
        overdue_copy = available_copies.pop(0)
        mark_copy_as_rented(
            overdue_copy,
            borrower_name="Демо-читатель с просрочкой",
            rented_at=now - timedelta(days=45),
            expected_return_at=now - timedelta(days=5),
        )
        current_rented = [copy for copy in current_rented if copy.id != overdue_copy.id]
        changed = True

    if not current_rented and available_copies:
        current_copy = available_copies.pop(0)
        mark_copy_as_rented(
            current_copy,
            borrower_name="Активный демо-читатель",
            rented_at=now - timedelta(days=5),
            expected_return_at=now + timedelta(days=14),
        )
        changed = True

    if changed:
        db.session.commit()


def build_seeded_book_payload(zone_name, title_index):
    zone_number = zone_number_from_name(zone_name) or 0
    global_index = ((zone_number - 1) * SEEDED_BOOKS_PER_ZONE) + title_index

    return {
        "title": f"{zone_name} - книга коллекции {title_index:02d}",
        "author": f"Автор зоны {zone_number} {title_index:02d}",
        "isbn": f"{SEEDED_BOOK_ISBN_PREFIX}{global_index:04d}",
        "publisher": f"Издательство {zone_name}",
        "year": 2010 + ((global_index - 1) % 15),
    }


def build_seeded_copy_rfid(zone_name, title_index, copy_index):
    zone_number = zone_number_from_name(zone_name) or 0
    return f"RFID-Z{zone_number}-B{title_index:02d}-C{copy_index:02d}"


def seed_compact_catalog(zone_map):
    for zone_name in DEFAULT_ZONES:
        zone = zone_map[zone_name]

        for title_index in range(1, SEEDED_BOOKS_PER_ZONE + 1):
            payload = build_seeded_book_payload(zone_name, title_index)
            record = ensure_record(
                title=payload["title"],
                author=payload["author"],
                isbn=payload["isbn"],
                publisher=payload["publisher"],
                year=payload["year"],
            )
            db.session.flush()

            for copy_index in range(1, SEEDED_COPIES_PER_BOOK + 1):
                ensure_copy(
                    record,
                    zone,
                    build_seeded_copy_rfid(zone_name, title_index, copy_index),
                    status="available",
                )

    db.session.commit()


def get_next_generated_book_index():
    max_index = 0
    isbn_values = db.session.execute(
        db.select(BibliographicRecord.isbn).where(
            BibliographicRecord.isbn.like(f"{GENERATED_BOOK_ISBN_PREFIX}%")
        )
    ).scalars()

    for isbn in isbn_values:
        if not isbn:
            continue
        suffix = isbn[len(GENERATED_BOOK_ISBN_PREFIX) :]
        if suffix.isdigit():
            max_index = max(max_index, int(suffix))

    return max_index + 1


def build_generated_book_payload(index, zone_name):
    zone_number = zone_number_from_name(zone_name) or 0
    author_number = ((index - 1) % 20) + 1
    publisher_number = ((zone_number - 1) % 5) + 1 if zone_number else 1

    return {
        "title": f"{zone_name} - тестовая книга {index:04d}",
        "author": f"Демо-автор {author_number:02d}",
        "isbn": f"{GENERATED_BOOK_ISBN_PREFIX}{index:04d}",
        "publisher": f"Академическое демо-издательство {publisher_number}",
        "year": 2008 + (index % 16),
        "rfid": f"{GENERATED_RFID_PREFIX}-Z{zone_number}-{index:04d}",
    }


def ensure_large_test_dataset(zone_map):
    next_index = get_next_generated_book_index()

    for zone_name in DEFAULT_ZONES:
        zone = zone_map[zone_name]
        distinct_record_ids = {
            bibliographic_record_id
            for (bibliographic_record_id,) in db.session.query(Copy.bibliographic_record_id)
            .filter(Copy.storage_zone_id == zone.id)
            .distinct()
            .all()
            if bibliographic_record_id is not None
        }

        while len(distinct_record_ids) < MIN_DISTINCT_BOOKS_PER_ZONE:
            payload = build_generated_book_payload(next_index, zone_name)
            record = ensure_record(
                title=payload["title"],
                author=payload["author"],
                isbn=payload["isbn"],
                publisher=payload["publisher"],
                year=payload["year"],
            )
            db.session.flush()
            ensure_copy(record, zone, payload["rfid"], status="available")
            db.session.flush()
            distinct_record_ids.add(record.id)
            next_index += 1

    db.session.commit()


def reset_copy_to_available(copy):
    copy.status = "available"
    copy.borrower_name = None
    copy.rented_at = None
    copy.expected_return_at = None
    copy.returned_at = None


def mark_copy_as_lost(copy):
    copy.status = "lost"
    copy.borrower_name = None
    copy.rented_at = None
    copy.expected_return_at = None
    copy.returned_at = None


def mark_copy_as_rented(copy, borrower_name, rented_at, expected_return_at):
    copy.status = "rented"
    copy.borrower_name = borrower_name
    copy.rented_at = rented_at
    copy.expected_return_at = expected_return_at
    copy.returned_at = None


def ensure_zone_status_variety(zone_map):
    now = datetime.utcnow()

    for zone_name in DEFAULT_ZONES:
        zone = zone_map[zone_name]
        zone_number = zone_number_from_name(zone.name) or 0
        all_copies = Copy.query.filter_by(storage_zone_id=zone.id).order_by(Copy.id.asc()).all()
        generated_copies = [
            copy
            for copy in all_copies
            if (copy.rfid_tag or "").startswith(f"{GENERATED_RFID_PREFIX}-Z{zone_number}-")
        ]

        current_lost = [
            copy for copy in all_copies if normalize_copy_status(copy.status) == "lost"
        ]
        if len(current_lost) < MIN_LOST_BOOKS_PER_ZONE:
            available_generated = [
                copy
                for copy in generated_copies
                if normalize_copy_status(copy.status) == "available"
            ]
            for copy in available_generated[: MIN_LOST_BOOKS_PER_ZONE - len(current_lost)]:
                mark_copy_as_lost(copy)

        current_rented = [
            copy for copy in all_copies if normalize_copy_status(copy.status) == "rented"
        ]
        current_overdue = [copy for copy in current_rented if is_copy_overdue(copy)]

        if len(current_rented) < MIN_RENTED_BOOKS_PER_ZONE:
            available_generated = [
                copy
                for copy in generated_copies
                if normalize_copy_status(copy.status) == "available"
            ]
            needed = MIN_RENTED_BOOKS_PER_ZONE - len(current_rented)
            for index, copy in enumerate(available_generated[:needed], start=1):
                if len(current_overdue) < MIN_OVERDUE_RENTED_BOOKS_PER_ZONE:
                    rented_at = now - timedelta(days=45 + index + zone_number)
                    expected_return_at = now - timedelta(days=10 + index)
                else:
                    rented_at = now - timedelta(days=8 + index + zone_number)
                    expected_return_at = now + timedelta(days=14 + index)

                mark_copy_as_rented(
                    copy,
                    borrower_name=f"{zone.name} - читатель {index:02d}",
                    rented_at=rented_at,
                    expected_return_at=expected_return_at,
                )
                current_rented.append(copy)
                if expected_return_at < now:
                    current_overdue.append(copy)

        if len(current_overdue) < MIN_OVERDUE_RENTED_BOOKS_PER_ZONE:
            rentable_generated = [
                copy
                for copy in generated_copies
                if normalize_copy_status(copy.status) == "rented" and not is_copy_overdue(copy)
            ]
            needed_overdue = MIN_OVERDUE_RENTED_BOOKS_PER_ZONE - len(current_overdue)
            for index, copy in enumerate(rentable_generated[:needed_overdue], start=1):
                copy.rented_at = now - timedelta(days=52 + index + zone_number)
                copy.expected_return_at = now - timedelta(days=6 + index)

    db.session.commit()


def get_seeded_session_name(zone_name):
    return f"{SEEDED_SESSION_NAME_PREFIX} - {zone_name} - сбалансированный"


def get_legacy_seeded_session_name(zone_name):
    return f"{LEGACY_SEEDED_SESSION_NAME_PREFIX} - {zone_name} Balanced"


def get_legacy_zone_name(zone_name):
    zone_number = zone_number_from_name(zone_name)
    if zone_number and 1 <= zone_number <= len(LEGACY_DEFAULT_ZONES):
        return LEGACY_DEFAULT_ZONES[zone_number - 1]
    return None


def ensure_seeded_demo_sessions(zone_map):
    for zone_name in DEFAULT_ZONES:
        zone = zone_map[zone_name]
        zone_number = zone_number_from_name(zone.name) or 0
        session_name = get_seeded_session_name(zone.name)
        session_date = datetime.utcnow() - timedelta(days=max(zone_number, 1))

        session = InventorySession.query.filter_by(name=session_name).first()
        if not session:
            legacy_zone_name = get_legacy_zone_name(zone.name)
            legacy_session_name = (
                get_legacy_seeded_session_name(legacy_zone_name) if legacy_zone_name else None
            )
            if legacy_session_name:
                session = InventorySession.query.filter_by(name=legacy_session_name).first()
        if not session:
            session = InventorySession(
                name=session_name,
                date=session_date,
                status="active",
                storage_zone=zone,
                scan_scope=SESSION_SCOPE_SINGLE,
            )
            db.session.add(session)
            db.session.flush()
        else:
            session.name = session_name
            session.date = session_date
            session.status = "active"
            session.storage_zone = zone
            session.scan_scope = SESSION_SCOPE_SINGLE
            db.session.flush()
            InspectionResult.query.filter_by(session_id=session.id).delete(
                synchronize_session=False
            )
            db.session.flush()

        zone_available_copies = (
            Copy.query.options(
                selectinload(Copy.bibliographic_record),
                selectinload(Copy.storage_zone),
            )
            .filter_by(storage_zone_id=zone.id, status="available")
            .order_by(Copy.id.asc())
            .all()
        )
        found_candidates = zone_available_copies[:SEEDED_FOUND_SCANS_PER_ZONE]

        misplaced_candidates = (
            Copy.query.options(
                selectinload(Copy.bibliographic_record),
                selectinload(Copy.storage_zone),
            )
            .filter(Copy.storage_zone_id != zone.id, Copy.status == "available")
            .order_by(Copy.id.asc())
            .limit(SEEDED_MISPLACED_SCANS_PER_ZONE)
            .all()
        )

        timestamp = session_date + timedelta(hours=9)

        for copy in found_candidates:
            result = InspectionResult(timestamp=timestamp)
            apply_result_snapshot(result, session, "found", copy=copy, rfid_tag=copy.rfid_tag)
            db.session.add(result)
            timestamp += timedelta(minutes=1)

        for copy in misplaced_candidates:
            result = InspectionResult(timestamp=timestamp)
            apply_result_snapshot(
                result,
                session,
                "misplaced",
                copy=copy,
                rfid_tag=copy.rfid_tag,
            )
            db.session.add(result)
            timestamp += timedelta(minutes=1)

        for unknown_index in range(1, SEEDED_UNKNOWN_SCANS_PER_ZONE + 1):
            result = InspectionResult(timestamp=timestamp)
            apply_result_snapshot(
                result,
                session,
                "unknown",
                copy=None,
                rfid_tag=f"RFID-UNKNOWN-Z{zone_number}-{unknown_index:02d}",
            )
            db.session.add(result)
            timestamp += timedelta(minutes=1)

        db.session.commit()
        complete_inventory_session(session)


def seed_demo_data():
    zones = ensure_default_zones()
    zone_map = {zone.name: zone for zone in zones}
    seed_compact_catalog(zone_map)
    ensure_demo_circulation_examples()
    return zone_map


def apply_result_snapshot(result, session, status, copy=None, rfid_tag=None, notes=None):
    result.session_id = session.id
    result.copy = copy
    result.rfid_tag = rfid_tag or (copy.rfid_tag if copy else None)
    result.status = status
    result.book_title = (
        copy.bibliographic_record.title
        if copy and copy.bibliographic_record
        else result.book_title
    )
    result.expected_title = (
        copy.bibliographic_record.title if copy and copy.bibliographic_record else None
    )
    result.copy_status = normalize_copy_status(copy.status) if copy else "unknown"
    result.zone = get_session_scope_label(session)
    result.expected_zone = copy.storage_zone.name if copy and copy.storage_zone else None
    result.borrower_name = copy.borrower_name if copy else None
    result.expected_return_at = copy.expected_return_at if copy else None
    result.notes = (notes or "").strip() or None


def filter_copies_for_session_scope(query, session):
    if session_scans_all_zones(session):
        return query
    return query.filter_by(storage_zone_id=session.storage_zone_id)


def find_conflicting_active_session(zone, scan_scope):
    active_query = (
        InventorySession.query.options(
            selectinload(InventorySession.storage_zone),
            selectinload(InventorySession.responsible_user),
        )
        .filter_by(status="active")
        .order_by(InventorySession.date.desc(), InventorySession.id.desc())
    )

    if scan_scope == SESSION_SCOPE_ALL:
        return active_query.first()

    return active_query.filter(
        or_(
            InventorySession.scan_scope == SESSION_SCOPE_ALL,
            InventorySession.storage_zone_id == zone.id,
        )
    ).first()


def load_session_with_results(session_id):
    return (
        InventorySession.query.options(
            selectinload(InventorySession.storage_zone),
            selectinload(InventorySession.responsible_user).selectinload(User.role),
            selectinload(InventorySession.inspection_results)
            .selectinload(InspectionResult.copy)
            .selectinload(Copy.bibliographic_record),
            selectinload(InventorySession.inspection_results)
            .selectinload(InspectionResult.copy)
            .selectinload(Copy.storage_zone),
        )
        .filter_by(id=session_id)
        .first()
    )


def build_session_report_rows(sessions):
    rows = []
    for session in sessions:
        grouped_results = build_grouped_results(session)
        rows.append(
            {
                "session": session,
                "summary": build_session_summary(session, grouped_results),
            }
        )
    return rows


def build_zone_report_rows():
    rows = []
    zones = StorageZone.query.options(selectinload(StorageZone.copies)).order_by(StorageZone.id.asc()).all()

    for zone in zones:
        counts = {"total": 0, "available": 0, "rented": 0, "lost": 0}
        for copy in zone.copies:
            counts["total"] += 1
            counts[normalize_copy_status(copy.status)] += 1
        rows.append({"zone": zone, "counts": counts})

    return rows


def build_reports_context():
    active_rentals = (
        Copy.query.options(
            selectinload(Copy.bibliographic_record),
            selectinload(Copy.storage_zone),
        )
        .filter_by(status="rented")
        .order_by(Copy.expected_return_at.asc())
        .all()
    )
    overdue_copies = [copy for copy in active_rentals if is_copy_overdue(copy)]
    recent_sessions = (
        InventorySession.query.options(
            selectinload(InventorySession.storage_zone),
            selectinload(InventorySession.responsible_user).selectinload(User.role),
            selectinload(InventorySession.inspection_results),
        )
        .order_by(InventorySession.date.desc(), InventorySession.id.desc())
        .limit(10)
        .all()
    )
    discrepancy_results = (
        InspectionResult.query.options(
            selectinload(InspectionResult.inventory_session).selectinload(
                InventorySession.storage_zone
            ),
            selectinload(InspectionResult.inventory_session).selectinload(
                InventorySession.responsible_user
            ),
            selectinload(InspectionResult.copy).selectinload(Copy.bibliographic_record),
        )
        .filter(InspectionResult.status.in_(RESULT_DISCREPANCY_STATUSES))
        .order_by(InspectionResult.timestamp.desc(), InspectionResult.id.desc())
        .limit(15)
        .all()
    )
    session_rows = build_session_report_rows(recent_sessions)
    zone_rows = build_zone_report_rows()
    total_sessions = InventorySession.query.count()
    active_sessions = InventorySession.query.filter_by(status="active").count()
    completed_sessions = InventorySession.query.filter_by(status="completed").count()

    stats = {
        "total_sessions": total_sessions,
        "active_sessions": active_sessions,
        "completed_sessions": completed_sessions,
        "results_total": InspectionResult.query.count(),
        "missing": InspectionResult.query.filter_by(status="missing").count(),
        "misplaced": InspectionResult.query.filter_by(status="misplaced").count(),
        "unknown": InspectionResult.query.filter_by(status="unknown").count(),
        "rented_out": InspectionResult.query.filter_by(status="rented_out").count(),
        "active_rentals": len(active_rentals),
        "overdue": len(overdue_copies),
    }

    return {
        "active_rentals": active_rentals,
        "overdue_copies": overdue_copies,
        "session_rows": session_rows,
        "discrepancy_results": discrepancy_results,
        "zone_rows": zone_rows,
        "stats": stats,
    }


def build_result_export_rows(results):
    rows = []
    for result in results:
        session = result.inventory_session
        responsible_user = session.responsible_user if session else None
        rows.append(
            [
                session.id if session else "",
                session.name if session else "",
                get_session_scope_label(session) if session else "",
                responsible_user.username if responsible_user else "",
                get_role_label(getattr(getattr(responsible_user, "role", None), "name", None))
                if responsible_user
                else "",
                get_result_status_label(result.status),
                result.rfid_tag or "",
                result.book_title or result.expected_title or "",
                result.copy_id or "",
                result.expected_zone or "",
                result.zone or (get_session_scope_label(session) if session else ""),
                result.borrower_name or "",
                format_datetime_value(result.expected_return_at),
                result.notes or "",
                format_datetime_value(result.timestamp),
            ]
        )
    return rows


def get_demo_sample_rfids(session=None):
    samples = []
    seen_rfids = set()
    if session and session_scans_all_zones(session):
        configured_examples = [
            ("Известный пример", DEFAULT_ZONES[0], "available"),
            ("Пример из другой зоны", DEFAULT_ZONES[1], "available"),
        ]
    else:
        session_zone_name = (
            session.storage_zone.name
            if session and session.storage_zone
            else DEFAULT_ZONES[0]
        )
        other_zone_name = next(
            (zone_name for zone_name in DEFAULT_ZONES if zone_name != session_zone_name),
            DEFAULT_ZONES[1],
        )
        configured_examples = [
            (f"{session_zone_name}: совпадение", session_zone_name, "available"),
            (f"{other_zone_name}: пример не на месте", other_zone_name, "available"),
        ]

    for label, zone_name, status in configured_examples:
        query = (
            Copy.query.join(StorageZone)
            .filter(StorageZone.name == zone_name)
            .order_by(Copy.id.asc())
        )
        if status:
            query = query.filter(Copy.status == status)
        copy = query.first()
        if copy and copy.rfid_tag not in seen_rfids:
            samples.append({"label": label, "rfid": copy.rfid_tag})
            seen_rfids.add(copy.rfid_tag)

    rented_copy = Copy.query.filter_by(status="rented").order_by(Copy.expected_return_at.asc()).first()
    if rented_copy and rented_copy.rfid_tag not in seen_rfids:
        samples.append({"label": "Выданный экземпляр", "rfid": rented_copy.rfid_tag})
        seen_rfids.add(rented_copy.rfid_tag)

    samples.append({"label": "Неизвестный пример", "rfid": "RFID-UNKNOWN-DEMO"})
    return samples


def build_grouped_results(session):
    grouped = {
        "found": [],
        "rented_out": [],
        "missing": [],
        "misplaced": [],
        "unknown": [],
    }

    ordered_results = sorted(
        session.inspection_results,
        key=lambda result: result.timestamp or datetime.min,
        reverse=True,
    )

    for result in ordered_results:
        grouped[normalize_result_status(result.status)].append(result)

    return grouped


def build_session_summary(session, grouped_results):
    total_expected = filter_copies_for_session_scope(Copy.query, session).count()
    overdue_count = sum(
        1 for result in grouped_results["rented_out"] if result_is_overdue(result)
    )

    return {
        "total_expected": total_expected,
        "found": len(grouped_results["found"]),
        "rented_out": len(grouped_results["rented_out"]),
        "missing": len(grouped_results["missing"]),
        "misplaced": len(grouped_results["misplaced"]),
        "unknown": len(grouped_results["unknown"]),
        "overdue_rented_items": overdue_count,
        "total_recorded": len(session.inspection_results),
    }


def complete_inventory_session(session):
    if session.status == "completed":
        grouped_results = build_grouped_results(session)
        return {
            "already_completed": True,
            "created_missing": 0,
            "created_rented_out": 0,
            "summary": build_session_summary(session, grouped_results),
        }

    expected_copies = Copy.query.options(
        selectinload(Copy.bibliographic_record),
        selectinload(Copy.storage_zone),
    )
    expected_copies = filter_copies_for_session_scope(expected_copies, session).all()

    existing_copy_ids = {result.copy_id for result in session.inspection_results if result.copy_id}
    created_missing = 0
    created_rented_out = 0

    for copy in expected_copies:
        if copy.id in existing_copy_ids:
            continue

        result_status = "rented_out" if normalize_copy_status(copy.status) == "rented" else "missing"
        result = InspectionResult(timestamp=datetime.utcnow())
        apply_result_snapshot(result, session, result_status, copy=copy, rfid_tag=copy.rfid_tag)
        db.session.add(result)

        if result_status == "rented_out":
            created_rented_out += 1
        else:
            created_missing += 1

    session.status = "completed"
    db.session.commit()

    refreshed_session = InventorySession.query.options(
        selectinload(InventorySession.inspection_results).selectinload(InspectionResult.copy)
    ).filter_by(id=session.id).first()
    grouped_results = build_grouped_results(refreshed_session)

    return {
        "already_completed": False,
        "created_missing": created_missing,
        "created_rented_out": created_rented_out,
        "summary": build_session_summary(refreshed_session, grouped_results),
    }


@login_manager.user_loader
def load_user(user_id):
    return User.query.get(int(user_id))


@app.context_processor
def inject_template_helpers():
    return {
        "current_user_must_change_password": admin_password_change_required(),
        "csrf_token": generate_csrf_token,
        "current_user_can_view_books": current_user_can_view_books,
        "current_user_can_manage_circulation": current_user_can_manage_circulation,
        "current_user_can_run_inventory": current_user_can_run_inventory,
        "current_user_can_create_inventory_sessions": current_user_can_create_inventory_sessions,
        "current_user_can_view_admin": current_user_can_view_admin,
        "demo_admin_credentials_enabled": app.config["USING_DEMO_ADMIN_CREDENTIALS"],
        "temporary_admin_login_available": temporary_admin_login_available(),
        "get_activity_username_label": get_activity_username_label,
        "get_copy_status_label": get_copy_status_label,
        "get_entity_type_label": get_entity_type_label,
        "get_first_present_attribute": get_first_present_attribute,
        "get_role_label": get_role_label,
        "get_result_status_label": get_result_status_label,
        "get_responsible_user_label": get_responsible_user_label,
        "get_session_status_label": get_session_status_label,
        "get_user_role_name": get_user_role_name,
        "get_zone_description_value": get_zone_description_value,
        "is_copy_overdue": is_copy_overdue,
        "result_is_overdue": result_is_overdue,
        "normalize_result_status": normalize_result_status,
        "session_scans_all_zones": session_scans_all_zones,
        "get_session_scope_label": get_session_scope_label,
        "is_seeded_demo_session": is_seeded_demo_session,
        "user_is_active": user_is_active,
        "now": datetime.utcnow(),
    }


@app.route("/")
def index():
    if current_user.is_authenticated:
        return redirect(url_for(get_home_endpoint_for_user()))
    return render_template("index.html")


@app.route("/login", methods=["GET", "POST"])
def login():
    if current_user.is_authenticated:
        if admin_password_change_required():
            return redirect(url_for("admin_password_change"))
        return redirect(url_for(get_home_endpoint_for_user()))

    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        if not username or not password:
            log_validation_failure("Попытка входа без имени пользователя или адреса электронной почты, либо без пароля.")
            flash("Укажите имя пользователя или адрес электронной почты, а также пароль.", "danger")
            return render_template("login.html")

        user = User.query.filter(
            or_(User.username == username, User.email == username)
        ).first()

        if user and check_password_hash(user.password_hash, password):
            if not user_is_active(user):
                log_action(
                    "login_failed",
                    entity_type="user",
                    entity_id=user.id,
                    details=f"Неудачная попытка входа для неактивного пользователя: {user.username}",
                )
                flash("Эта учетная запись неактивна. Обратитесь к администратору.", "danger")
                return render_template("login.html")
            login_user(user)
            rotate_csrf_token()
            log_action(
                "login_success",
                entity_type="user",
                entity_id=user.id,
                    details=f"Успешный вход для имени пользователя или адреса электронной почты: {username}",
            )
            if admin_password_change_required(user):
                flash(
                    "Для продолжения администратор должен задать новый пароль.",
                    "warning",
                )
                return redirect(url_for("admin_password_change"))
            flash("Вход выполнен успешно.", "success")
            return redirect(url_for(get_home_endpoint_for_user(user)))

        log_action(
            "login_failed",
            entity_type="user",
            entity_id=username or "unknown",
            details=f"Неудачная попытка входа для имени пользователя или адреса электронной почты: {username or 'unknown'}",
        )
        flash("Неверное имя пользователя или пароль.", "danger")

    return render_template("login.html")


@app.route("/register", methods=["GET", "POST"])
def register():
    if current_user.is_authenticated:
        if admin_password_change_required():
            return redirect(url_for("admin_password_change"))
        return redirect(url_for(get_home_endpoint_for_user()))

    if request.method == "POST":
        username = request.form.get("regUsername", "").strip()
        email = request.form.get("regEmail", "").strip()
        password = request.form.get("regPassword", "")
        role_name = normalize_role_name(request.form.get("regRole", ROLE_CLERK))
        allowed_registration_roles = {ROLE_CLERK, ROLE_INSPECTOR}

        username_error = validate_username(username)
        email_error = validate_email_address(email)
        password_error = validate_password_policy(password)

        if username_error:
            log_validation_failure(username_error)
            flash(username_error, "danger")
            return redirect(url_for("register"))

        if email_error:
            log_validation_failure(email_error)
            flash(email_error, "danger")
            return redirect(url_for("register"))

        if password_error:
            log_password_policy_failure(
                f"Регистрация отклонена для {username or 'unknown'}: {password_error}"
            )
            flash(password_error, "danger")
            return redirect(url_for("register"))

        if User.query.filter_by(username=username).first():
            log_validation_failure(f"Регистрация отклонена: имя пользователя {username} уже занято.")
            flash("Это имя пользователя уже занято.", "danger")
            return redirect(url_for("register"))

        if User.query.filter_by(email=email).first():
            log_validation_failure(f"Регистрация отклонена: адрес электронной почты {email} уже зарегистрирован.")
            flash("Этот адрес электронной почты уже зарегистрирован.", "danger")
            return redirect(url_for("register"))

        if role_name not in allowed_registration_roles:
            log_validation_failure(
                f"Регистрация отклонена: роль {role_name or 'unknown'} недоступна для публичной регистрации."
            )
            flash(
                "Через публичную страницу регистрации можно создать только учетные записи библиотекаря и инспектора.",
                "danger",
            )
            return redirect(url_for("register"))

        role = Role.query.filter_by(name=role_name).first()
        if not role:
            log_validation_failure(f"Регистрация отклонена: роль {role_name or 'unknown'} недоступна.")
            flash("Выбранная роль недоступна.", "danger")
            return redirect(url_for("register"))

        user = User(
            username=username,
            email=email,
            password_hash=generate_password_hash(password),
            role=role,
        )
        db.session.add(user)
        db.session.commit()
        log_action(
            "register_success",
            entity_type="user",
            entity_id=user.id,
            details=f"Зарегистрирована новая учетная запись {role_name or 'user'} для {username}",
        )

        flash("Регистрация завершена. Теперь можно войти.", "success")
        return redirect(url_for("login"))

    return render_template("register.html")


@app.route("/admin/password/change", methods=["GET", "POST"])
@login_required
def admin_password_change():
    if not admin_password_change_required():
        return redirect(url_for(get_home_endpoint_for_user()))

    user = current_user._get_current_object()

    if request.method == "POST":
        password = request.form.get("new_password", "")
        confirm_password = request.form.get("confirm_password", "")
        password_error = validate_password_submission(
            password,
            confirm_password,
            entity_type="user",
            entity_id=user.id,
        )

        if password_error:
            if password_error == "Пароль и подтверждение не совпадают.":
                log_validation_failure(password_error, entity_type="user", entity_id=user.id)
            flash(password_error, "danger")
        else:
            user.password_hash = generate_password_hash(password)
            user.password_change_required = False
            db.session.commit()
            rotate_csrf_token()
            log_action(
                "admin_password_changed",
                entity_type="user",
                entity_id=user.id,
                details=f"Администратор {user.username} заменил временный демо-пароль.",
            )
            flash(
                "Пароль администратора обновлен. Используйте новый пароль для следующих входов.",
                "success",
            )
            return redirect(url_for("admin"))

    return render_template("admin_password_change.html")


@app.route("/logout")
@login_required
def logout():
    log_action(
        "logout",
        entity_type="user",
        entity_id=getattr(current_user, "id", None),
        details=f"Выход из системы для пользователя: {getattr(current_user, 'username', 'Анонимно')}",
    )
    logout_user()
    flask_session.pop("csrf_token", None)
    flash("Вы вышли из системы.", "info")
    return redirect(url_for("index"))


@app.route("/books")
@login_required
@roles_required(ROLE_ADMIN, ROLE_CLERK, ROLE_INSPECTOR)
def books():
    page = request.args.get("page", 1, type=int)
    search = request.args.get("search", "").strip()
    selected_zone_id = request.args.get("zone_id", type=int)
    zones = StorageZone.query.order_by(StorageZone.id.asc()).all()
    selected_zone = db.session.get(StorageZone, selected_zone_id) if selected_zone_id else None

    statement = (
        db.select(BibliographicRecord)
        .options(selectinload(BibliographicRecord.copies).selectinload(Copy.storage_zone))
        .order_by(BibliographicRecord.title.asc())
    )

    if search:
        pattern = f"%{search}%"
        statement = statement.where(
            or_(
                BibliographicRecord.title.ilike(pattern),
                BibliographicRecord.author.ilike(pattern),
                BibliographicRecord.isbn.ilike(pattern),
            )
        )

    if selected_zone:
        statement = statement.where(
            BibliographicRecord.copies.any(Copy.storage_zone_id == selected_zone.id)
        )

    records = db.paginate(statement, page=page, per_page=BOOKS_PER_PAGE, error_out=False)
    availability = {record.id: get_book_availability(record) for record in records.items}

    return render_template(
        "books.html",
        records=records,
        availability=availability,
        search=search,
        zones=zones,
        selected_zone=selected_zone,
        selected_zone_id=selected_zone.id if selected_zone else None,
    )


@app.route("/books/<int:id>")
@login_required
@roles_required(ROLE_ADMIN, ROLE_CLERK, ROLE_INSPECTOR)
def book_detail(id):
    book = (
        BibliographicRecord.query.options(
            selectinload(BibliographicRecord.copies).selectinload(Copy.storage_zone)
        )
        .filter_by(id=id)
        .first_or_404()
    )
    copies = sorted(book.copies, key=lambda copy: copy.id)
    availability = get_book_availability(book)
    return render_template(
        "book_detail.html",
        book=book,
        copies=copies,
        availability=availability,
    )


@app.route("/copies/<int:copy_id>/rent", methods=["POST"])
@login_required
@roles_required(
    ROLE_ADMIN,
    ROLE_CLERK,
    message="Выдавать экземпляры могут только администратор и библиотекарь.",
    fallback_endpoint="books",
)
def rent_copy(copy_id):
    copy = Copy.query.get_or_404(copy_id)
    borrower_name = request.form.get("borrower_name", "").strip()

    if not borrower_name:
        log_validation_failure(
            f"Попытка выдать экземпляр {copy.id} без имени читателя.",
            entity_type="copy",
            entity_id=copy.id,
        )
        flash("Для выдачи экземпляра укажите имя читателя.", "warning")
        return redirect(url_for("book_detail", id=copy.bibliographic_record_id))
    if len(borrower_name) > MAX_BORROWER_NAME_LENGTH:
        log_validation_failure(
            f"Попытка выдать экземпляр {copy.id} с именем читателя длиннее {MAX_BORROWER_NAME_LENGTH} символов.",
            entity_type="copy",
            entity_id=copy.id,
        )
        flash(
            f"Имя читателя должно содержать не более {MAX_BORROWER_NAME_LENGTH} символов.",
            "warning",
        )
        return redirect(url_for("book_detail", id=copy.bibliographic_record_id))

    if normalize_copy_status(copy.status) != "available":
        flash("Этот экземпляр сейчас недоступен для выдачи.", "warning")
        return redirect(url_for("book_detail", id=copy.bibliographic_record_id))

    now = datetime.utcnow()
    copy.status = "rented"
    copy.borrower_name = borrower_name
    copy.rented_at = now
    copy.expected_return_at = now + timedelta(days=30)
    copy.returned_at = None
    db.session.commit()
    log_action(
        "copy_rented",
        entity_type="copy",
        entity_id=copy.id,
        details=f"Экземпляр {copy.id} ({copy.rfid_tag}) выдан читателю {borrower_name}",
    )

    flash(f"Экземпляр {copy.rfid_tag} выдан читателю {borrower_name}.", "success")
    return redirect(url_for("book_detail", id=copy.bibliographic_record_id))


@app.route("/copies/<int:copy_id>/return", methods=["POST"])
@login_required
@roles_required(
    ROLE_ADMIN,
    ROLE_CLERK,
    message="Возвращать экземпляры могут только администратор и библиотекарь.",
    fallback_endpoint="books",
)
def return_copy(copy_id):
    copy = Copy.query.get_or_404(copy_id)

    if normalize_copy_status(copy.status) != "rented":
        flash("Этот экземпляр уже в наличии и не может быть возвращен.", "warning")
        return redirect(url_for("book_detail", id=copy.bibliographic_record_id))

    reset_copy_to_available(copy)
    copy.returned_at = datetime.utcnow()
    db.session.commit()
    log_action(
        "copy_returned",
        entity_type="copy",
        entity_id=copy.id,
        details=f"Экземпляр {copy.id} ({copy.rfid_tag}) возвращен на склад",
    )

    flash(f"Экземпляр {copy.rfid_tag} возвращен и снова помещен в фонд.", "success")
    return redirect(url_for("book_detail", id=copy.bibliographic_record_id))


@app.route("/copies/<int:copy_id>/retrieve", methods=["POST"])
@login_required
@roles_required(
    ROLE_ADMIN,
    ROLE_CLERK,
    message="Возвращать найденные экземпляры в фонд могут только администратор и библиотекарь.",
    fallback_endpoint="books",
)
def retrieve_copy(copy_id):
    copy = Copy.query.get_or_404(copy_id)
    current_status = normalize_copy_status(copy.status)

    if current_status == "available":
        flash("Этот экземпляр уже находится в фонде.", "warning")
        return redirect(url_for("book_detail", id=copy.bibliographic_record_id))

    reset_copy_to_available(copy)
    copy.returned_at = datetime.utcnow()
    db.session.commit()
    log_action(
        "copy_retrieved",
        entity_type="copy",
        entity_id=copy.id,
        details=f"Экземпляр {copy.id} ({copy.rfid_tag}) возвращен в фонд",
    )

    flash(f"Экземпляр {copy.rfid_tag} найден и возвращен в фонд.", "success")
    return redirect(url_for("book_detail", id=copy.bibliographic_record_id))


@app.route("/inventory-sessions")
@login_required
@roles_required(
    ROLE_ADMIN,
    ROLE_CLERK,
    ROLE_INSPECTOR,
    message="Открывать сеансы инвентаризации могут только сотрудники инвентаризации.",
)
def inventory_sessions():
    sessions = (
        InventorySession.query.options(
            selectinload(InventorySession.storage_zone),
            selectinload(InventorySession.responsible_user).selectinload(User.role),
            selectinload(InventorySession.inspection_results),
        )
        .order_by(InventorySession.date.desc(), InventorySession.id.desc())
        .all()
    )
    zones = StorageZone.query.order_by(StorageZone.id.asc()).all()
    inventory_users = get_inventory_staff_users()
    return render_template(
        "inventory_sessions.html",
        sessions=sessions,
        zones=zones,
        inventory_users=inventory_users,
        today=datetime.utcnow().date().isoformat(),
    )


@app.route("/inventory-sessions/create", methods=["POST"])
@login_required
@roles_required(
    ROLE_ADMIN,
    ROLE_INSPECTOR,
    message="Создавать сеансы инвентаризации могут только администратор и инспектор.",
)
def create_session():
    name = request.form.get("name", "").strip()
    date_value = request.form.get("date")
    selection = request.form.get("storage_zone_id", "").strip()
    responsible_user_id = request.form.get("responsible_user_id", type=int)

    anchor_zone = StorageZone.query.order_by(StorageZone.id.asc()).first()
    if not anchor_zone:
        flash("Зоны хранения недоступны.", "danger")
        return redirect(url_for("inventory_sessions"))

    scan_scope = SESSION_SCOPE_SINGLE
    zone = None

    if selection == "all":
        scan_scope = SESSION_SCOPE_ALL
        zone = anchor_zone
    else:
        try:
            zone_id = int(selection)
        except (TypeError, ValueError):
            zone_id = None
        zone = db.session.get(StorageZone, zone_id) if zone_id else None

    if not name:
        log_validation_failure("Для создания сеанса инвентаризации требуется название.")
        flash("Укажите название сеанса.", "warning")
        return redirect(url_for("inventory_sessions"))
    if len(name) > MAX_SESSION_NAME_LENGTH:
        log_validation_failure(
            f"Название сеанса инвентаризации превысило {MAX_SESSION_NAME_LENGTH} символов."
        )
        flash(
            f"Название сеанса должно содержать не более {MAX_SESSION_NAME_LENGTH} символов.",
            "warning",
        )
        return redirect(url_for("inventory_sessions"))
    if not zone:
        log_validation_failure("При создании сеанса инвентаризации указана неверная зона или область.")
        flash("Выберите одну из демо-зон хранения или вариант проверки всех зон.", "warning")
        return redirect(url_for("inventory_sessions"))

    responsible_user = db.session.get(User, responsible_user_id) if responsible_user_id else None
    if (
        not responsible_user
        or not user_is_active(responsible_user)
        or get_user_role_name(responsible_user) not in INVENTORY_STAFF_ROLES
    ):
        log_validation_failure("При создании сеанса инвентаризации указан неверный ответственный сотрудник.")
        flash("Выберите ответственного сотрудника для сеанса инвентаризации.", "warning")
        return redirect(url_for("inventory_sessions"))

    if date_value:
        try:
            session_date = datetime.strptime(date_value, "%Y-%m-%d")
        except ValueError:
            log_validation_failure("При создании сеанса инвентаризации указана неверная дата.")
            flash("Указана неверная дата сеанса.", "danger")
            return redirect(url_for("inventory_sessions"))
    else:
        session_date = datetime.utcnow()

    conflicting_session = find_conflicting_active_session(zone, scan_scope)
    if conflicting_session:
        flash(
            f"Завершите активный сеанс для области {get_session_scope_label(conflicting_session)}, прежде чем создавать новый.",
            "danger",
        )
        return redirect(url_for("inventory_sessions"))

    session = InventorySession(
        name=name,
        date=session_date,
        status="active",
        storage_zone=zone,
        responsible_user=responsible_user,
        scan_scope=scan_scope,
    )
    db.session.add(session)
    db.session.commit()
    log_action(
        "inventory_session_created",
        entity_type="inventory_session",
        entity_id=session.id,
        details=(
            f"Сеанс {session.id} создан для области {get_session_scope_label(session)} "
            f"и назначен пользователю {responsible_user.username}"
        ),
    )

    flash(
        f"Сеанс инвентаризации создан для области {get_session_scope_label(session)} и назначен пользователю {responsible_user.username}.",
        "success",
    )
    return redirect(url_for("session_detail", id=session.id))


@app.route("/inventory-sessions/<int:id>")
@login_required
@roles_required(
    ROLE_ADMIN,
    ROLE_CLERK,
    ROLE_INSPECTOR,
    message="Просматривать детали сеанса могут только сотрудники инвентаризации.",
)
def session_detail(id):
    session = load_session_with_results(id)
    if not session:
        abort(404)

    grouped_results = build_grouped_results(session)
    summary = build_session_summary(session, grouped_results)

    return render_template(
        "session_detail.html",
        session=session,
        grouped_results=grouped_results,
        summary=summary,
    )


@app.route("/scan/<int:session_id>")
@login_required
@roles_required(
    ROLE_ADMIN,
    ROLE_CLERK,
    ROLE_INSPECTOR,
    message="Сканировать инвентаризацию могут только сотрудники инвентаризации.",
)
def scan_inventory(session_id):
    session = (
        InventorySession.query.options(
            selectinload(InventorySession.storage_zone),
            selectinload(InventorySession.responsible_user).selectinload(User.role),
            selectinload(InventorySession.inspection_results),
        )
        .filter_by(id=session_id)
        .first_or_404()
    )
    grouped_results = build_grouped_results(session)
    summary = build_session_summary(session, grouped_results)
    sample_rfids = get_demo_sample_rfids(session)

    return render_template(
        "scan_inventory.html",
        session=session,
        summary=summary,
        sample_rfids=sample_rfids,
    )


@app.route("/api/inventory-sessions/<int:session_id>/scan", methods=["POST"])
@login_required
@roles_required(
    ROLE_ADMIN,
    ROLE_CLERK,
    ROLE_INSPECTOR,
    message="Сканировать инвентаризацию могут только сотрудники инвентаризации.",
)
def scan_inventory_api(session_id):
    session = (
        InventorySession.query.options(
            selectinload(InventorySession.storage_zone),
            selectinload(InventorySession.responsible_user).selectinload(User.role),
        )
        .filter_by(id=session_id)
        .first()
    )
    if not session:
        return jsonify({"success": False, "message": "Сеанс инвентаризации не найден."}), 404

    if session.status == "completed":
        return jsonify({"success": False, "message": "Этот сеанс уже завершен."}), 400

    payload = request.get_json(silent=True) or {}
    rfid = (payload.get("rfid") or "").strip()
    notes = (payload.get("notes") or "").strip()
    if not rfid:
        log_validation_failure(
            f"Попытка сканирования в сеансе {session.id} без значения RFID.",
            entity_type="inventory_session",
            entity_id=session.id,
        )
        return jsonify({"success": False, "message": "Укажите значение RFID."}), 400
    if len(rfid) > MAX_RFID_LENGTH:
        log_validation_failure(
            f"Попытка сканирования в сеансе {session.id} использовала RFID длиннее {MAX_RFID_LENGTH} символов.",
            entity_type="inventory_session",
            entity_id=session.id,
        )
        return (
            jsonify(
                {
                    "success": False,
                    "message": f"RFID должен содержать не более {MAX_RFID_LENGTH} символов.",
                }
            ),
            400,
        )
    if len(notes) > MAX_NOTES_LENGTH:
        log_validation_failure(
            f"Попытка сканирования в сеансе {session.id} использовала заметки длиннее {MAX_NOTES_LENGTH} символов.",
            entity_type="inventory_session",
            entity_id=session.id,
        )
        return (
            jsonify(
                {
                    "success": False,
                    "message": f"Комментарий должен содержать не более {MAX_NOTES_LENGTH} символов.",
                }
            ),
            400,
        )

    existing_result = InspectionResult.query.filter_by(session_id=session.id, rfid_tag=rfid).first()
    if existing_result:
        status = normalize_result_status(existing_result.status)
        if status == "rented_out":
            status = "rented"
        log_action(
            "inventory_scan_duplicate",
            entity_type="inspection_result",
            entity_id=existing_result.id,
            details=f"RFID {rfid} уже был отсканирован в сеансе {session.id}",
        )
        return jsonify(
            {
                "success": True,
                "duplicate": True,
                "status": status,
                "message": "Этот RFID уже был отсканирован в данном сеансе.",
                "book_title": existing_result.book_title,
                "copy_id": existing_result.copy_id,
                "session_zone": get_session_scope_label(session),
                "expected_zone": existing_result.expected_zone,
                "borrower_name": existing_result.borrower_name,
                "expected_return_at": existing_result.expected_return_at.isoformat()
                if existing_result.expected_return_at
                else None,
                "overdue": result_is_overdue(existing_result),
                "notes": existing_result.notes,
            }
        )

    copy = (
        Copy.query.options(
            selectinload(Copy.bibliographic_record),
            selectinload(Copy.storage_zone),
        )
        .filter_by(rfid_tag=rfid)
        .first()
    )

    if not copy:
        result = InspectionResult(timestamp=datetime.utcnow())
        apply_result_snapshot(result, session, "unknown", copy=None, rfid_tag=rfid, notes=notes)
        db.session.add(result)
        db.session.commit()
        log_action(
            "inventory_scan_unknown",
            entity_type="inspection_result",
            entity_id=result.id,
            details=f"RFID {rfid} отсканирован как неизвестный в сеансе {session.id}",
        )
        return jsonify(
            {
                "success": True,
                "duplicate": False,
                "status": "unknown",
                "message": "RFID не зарегистрирован в системе.",
                "rfid": rfid,
                "session_zone": get_session_scope_label(session),
                "expected_zone": None,
                "overdue": False,
                "notes": result.notes,
            }
        )

    stored_status, message = classify_scan_result(session, copy)
    result = InspectionResult(timestamp=datetime.utcnow())
    apply_result_snapshot(result, session, stored_status, copy=copy, rfid_tag=rfid, notes=notes)
    db.session.add(result)
    db.session.commit()
    scan_action = {
        "found": "inventory_scan_found",
        "misplaced": "inventory_scan_misplaced",
        "rented_out": "inventory_scan_rented_out",
        "unknown": "inventory_scan_unknown",
    }.get(stored_status)
    if scan_action:
        log_action(
            scan_action,
            entity_type="inspection_result",
            entity_id=result.id,
            details=f"RFID {rfid} отсканирован со статусом {stored_status} в сеансе {session.id}",
        )

    api_status = "rented" if stored_status == "rented_out" else stored_status
    return jsonify(
        {
            "success": True,
            "duplicate": False,
            "status": api_status,
            "message": message,
            "rfid": rfid,
            "book_title": copy.bibliographic_record.title if copy.bibliographic_record else None,
            "copy_id": copy.id,
            "session_zone": get_session_scope_label(session),
            "expected_zone": copy.storage_zone.name if copy.storage_zone else None,
            "borrower_name": copy.borrower_name,
            "expected_return_at": copy.expected_return_at.isoformat()
            if copy.expected_return_at
            else None,
            "overdue": is_copy_overdue(copy),
            "notes": result.notes,
        }
    )


@app.route("/inventory-sessions/<int:session_id>/complete", methods=["POST"])
@login_required
@roles_required(
    ROLE_ADMIN,
    ROLE_CLERK,
    ROLE_INSPECTOR,
    message="Завершать сеансы инвентаризации могут только сотрудники инвентаризации.",
)
def complete_session_route(session_id):
    session = (
        InventorySession.query.options(
            selectinload(InventorySession.storage_zone),
            selectinload(InventorySession.inspection_results),
        )
        .filter_by(id=session_id)
        .first()
    )

    if not session:
        if wants_json_response():
            return jsonify({"success": False, "message": "Сеанс инвентаризации не найден."}), 404
        flash("Сеанс инвентаризации не найден.", "danger")
        return redirect(url_for("inventory_sessions"))

    result = complete_inventory_session(session)
    message = (
        "Сеанс уже был завершен."
        if result["already_completed"]
        else "Сеанс инвентаризации успешно завершен."
    )

    if wants_json_response():
        if result["created_missing"]:
            log_action(
                "inventory_scan_missing",
                entity_type="inventory_session",
                entity_id=session.id,
                details=f"При завершении сеанса {session.id} создано {result['created_missing']} записей об отсутствующих экземплярах",
            )
        if result["created_rented_out"]:
            log_action(
                "inventory_scan_rented_out",
                entity_type="inventory_session",
                entity_id=session.id,
                details=(
                    f"При завершении сеанса {session.id} создано "
                    f"{result['created_rented_out']} записей о выданных экземплярах"
                ),
            )
        log_action(
            "inventory_session_completed",
            entity_type="inventory_session",
            entity_id=session.id,
            details=(
                f"Сеанс {session.id} завершен"
                if not result["already_completed"]
                else f"Для сеанса {session.id} повторно запрошено завершение; он уже завершен"
            ),
        )
        return jsonify(
            {
                "success": True,
                "message": message,
                "summary": result["summary"],
                "created_missing": result["created_missing"],
                "created_rented_out": result["created_rented_out"],
            }
        )

    if result["created_missing"]:
        log_action(
            "inventory_scan_missing",
            entity_type="inventory_session",
            entity_id=session.id,
            details=f"При завершении сеанса {session.id} создано {result['created_missing']} записей об отсутствующих экземплярах",
        )
    if result["created_rented_out"]:
        log_action(
            "inventory_scan_rented_out",
            entity_type="inventory_session",
            entity_id=session.id,
            details=(
                f"При завершении сеанса {session.id} создано "
                f"{result['created_rented_out']} записей о выданных экземплярах"
            ),
        )
    log_action(
        "inventory_session_completed",
        entity_type="inventory_session",
        entity_id=session.id,
        details=(
            f"Сеанс {session.id} завершен"
            if not result["already_completed"]
            else f"Для сеанса {session.id} повторно запрошено завершение; он уже завершен"
        ),
    )
    flash(message, "success")
    return redirect(url_for("session_detail", id=session_id))


@app.route("/inspection-results")
@login_required
@roles_required(
    ROLE_ADMIN,
    ROLE_CLERK,
    ROLE_INSPECTOR,
    message="Просматривать результаты проверки могут только сотрудники инвентаризации.",
)
def inspection_results():
    status_filter = request.args.get("status", "").strip()
    date_from = request.args.get("date_from", "").strip()
    date_to = request.args.get("date_to", "").strip()

    query = InspectionResult.query.options(
        selectinload(InspectionResult.inventory_session).selectinload(
            InventorySession.storage_zone
        ),
        selectinload(InspectionResult.copy).selectinload(Copy.bibliographic_record),
    )

    if status_filter:
        query = query.filter_by(status=normalize_result_status(status_filter))

    if date_from:
        try:
            query = query.filter(
                InspectionResult.timestamp >= datetime.strptime(date_from, "%Y-%m-%d")
            )
        except ValueError:
            flash("Некорректная начальная дата была проигнорирована.", "warning")

    if date_to:
        try:
            query = query.filter(
                InspectionResult.timestamp < datetime.strptime(date_to, "%Y-%m-%d")
                + timedelta(days=1)
            )
        except ValueError:
            flash("Некорректная конечная дата была проигнорирована.", "warning")

    results = query.order_by(InspectionResult.timestamp.desc()).all()
    stats = {
        "found": InspectionResult.query.filter_by(status="found").count(),
        "rented_out": InspectionResult.query.filter_by(status="rented_out").count(),
        "missing": InspectionResult.query.filter_by(status="missing").count(),
        "misplaced": InspectionResult.query.filter_by(status="misplaced").count(),
        "unknown": InspectionResult.query.filter_by(status="unknown").count(),
        "total_sessions": InventorySession.query.count(),
    }

    return render_template(
        "inspection_results.html",
        results=results,
        stats=stats,
        selected_status=normalize_result_status(status_filter) if status_filter else "",
    )


@app.route("/reports")
@login_required
@roles_required(
    ROLE_ADMIN,
    ROLE_CLERK,
    ROLE_INSPECTOR,
    message="Просматривать отчеты могут только сотрудники инвентаризации.",
)
def reports():
    return render_template("reports.html", **build_reports_context())


@app.route("/admin")
@login_required
@roles_required(ROLE_ADMIN, message="Раздел администрирования доступен только администраторам.")
def admin():
    users = User.query.options(selectinload(User.role)).order_by(User.username.asc()).all()
    zones = StorageZone.query.order_by(StorageZone.id.asc()).all()
    stats = {
        "users_count": User.query.count(),
        "roles_count": Role.query.count(),
        "zones_count": len(zones),
        "active_sessions": InventorySession.query.filter_by(status="active").count(),
        "completed_sessions": InventorySession.query.filter_by(status="completed").count(),
        "missing_results": InspectionResult.query.filter_by(status="missing").count(),
        "misplaced_results": InspectionResult.query.filter_by(status="misplaced").count(),
        "unknown_results": InspectionResult.query.filter_by(status="unknown").count(),
    }
    log_action("admin_page_viewed", entity_type="admin", entity_id="overview", details="Открыта обзорная страница администрирования")
    return render_template("admin.html", users=users, zones=zones, stats=stats)


@app.route("/admin/users")
@login_required
@roles_required(ROLE_ADMIN, message="Управление пользователями доступно только администраторам.")
def admin_users():
    users = User.query.options(selectinload(User.role)).order_by(User.id.asc()).all()
    return render_template("admin_users.html", users=users)


@app.route("/admin/users/create", methods=["GET", "POST"])
@login_required
@roles_required(ROLE_ADMIN, message="Создавать пользователей могут только администраторы.")
def admin_user_create():
    roles = get_all_roles()
    form_values = {
        "username": "",
        "email": "",
        "role_name": ROLE_CLERK,
    }

    if request.method == "POST":
        form_values["username"] = request.form.get("username", "").strip()
        form_values["email"] = request.form.get("email", "").strip()
        form_values["role_name"] = normalize_role_name(request.form.get("role_name"))
        password = request.form.get("password", "")
        confirm_password = request.form.get("confirm_password", "")

        username_error = validate_username(form_values["username"])
        email_error = validate_email_address(form_values["email"])

        if username_error:
            log_validation_failure(username_error, entity_type="user", entity_id="create")
            flash(username_error, "danger")
        elif email_error:
            log_validation_failure(email_error, entity_type="user", entity_id="create")
            flash(email_error, "danger")
        elif not form_values["role_name"]:
            log_validation_failure("Для создания пользователя требуется роль.", entity_type="user", entity_id="create")
            flash("Выберите роль.", "danger")
        elif User.query.filter_by(username=form_values["username"]).first():
            log_validation_failure(
                f"Создание пользователя отклонено: имя {form_values['username']} уже существует.",
                entity_type="user",
                entity_id="create",
            )
            flash("Это имя пользователя уже занято.", "danger")
        elif User.query.filter_by(email=form_values["email"]).first():
            log_validation_failure(
                f"Создание пользователя отклонено: адрес электронной почты {form_values['email']} уже зарегистрирован.",
                entity_type="user",
                entity_id="create",
            )
            flash("Этот адрес электронной почты уже зарегистрирован.", "danger")
        else:
            password_error = validate_password_submission(
                password,
                confirm_password,
                entity_type="user",
                entity_id="create",
            )
            role = Role.query.filter_by(name=form_values["role_name"]).first()
            if password_error:
                if password_error == "Пароль и подтверждение не совпадают.":
                    log_validation_failure(password_error, entity_type="user", entity_id="create")
                flash(password_error, "danger")
            elif not role:
                log_validation_failure(
                    f"Создание пользователя отклонено: роль {form_values['role_name'] or 'unknown'} недоступна.",
                    entity_type="user",
                    entity_id="create",
                )
                flash("Выбранная роль недоступна.", "danger")
            else:
                user = User(
                    username=form_values["username"],
                    email=form_values["email"],
                    password_hash=generate_password_hash(password),
                    role=role,
                    active=True,
                )
                db.session.add(user)
                db.session.commit()
                log_action(
                    "admin_user_created",
                    entity_type="user",
                    entity_id=user.id,
                    details=f"Создан пользователь {user.username} с ролью {role.name}",
                )
                flash("Пользователь успешно создан.", "success")
                return redirect(url_for("admin_users"))

    return render_template(
        "admin_user_form.html",
        roles=roles,
        user=None,
        form_values=form_values,
        editing=False,
    )


@app.route("/admin/users/<int:user_id>/edit", methods=["GET", "POST"])
@login_required
@roles_required(ROLE_ADMIN, message="Редактировать пользователей могут только администраторы.")
def admin_user_edit(user_id):
    user = User.query.options(selectinload(User.role)).filter_by(id=user_id).first_or_404()
    roles = get_all_roles()
    form_values = {
        "username": user.username,
        "email": user.email,
        "role_name": get_user_role_name(user),
        "active": user_is_active(user),
    }

    if request.method == "POST":
        form_values["username"] = request.form.get("username", "").strip()
        form_values["email"] = request.form.get("email", "").strip()
        form_values["role_name"] = normalize_role_name(request.form.get("role_name"))
        form_values["active"] = bool(request.form.get("active"))

        username_error = validate_username(form_values["username"])
        email_error = validate_email_address(form_values["email"])

        if username_error:
            log_validation_failure(username_error, entity_type="user", entity_id=user.id)
            flash(username_error, "danger")
        elif email_error:
            log_validation_failure(email_error, entity_type="user", entity_id=user.id)
            flash(email_error, "danger")
        elif not form_values["role_name"]:
            log_validation_failure("При редактировании пользователя требуется роль.", entity_type="user", entity_id=user.id)
            flash("Выберите роль.", "danger")
        elif (
            User.query.filter(User.username == form_values["username"], User.id != user.id).first()
        ):
            log_validation_failure(
                f"Обновление пользователя отклонено: имя {form_values['username']} уже существует.",
                entity_type="user",
                entity_id=user.id,
            )
            flash("Это имя пользователя уже занято.", "danger")
        elif User.query.filter(User.email == form_values["email"], User.id != user.id).first():
            log_validation_failure(
                f"Обновление пользователя отклонено: адрес электронной почты {form_values['email']} уже зарегистрирован.",
                entity_type="user",
                entity_id=user.id,
            )
            flash("Этот адрес электронной почты уже зарегистрирован.", "danger")
        else:
            role = Role.query.filter_by(name=form_values["role_name"]).first()
            if not role:
                log_validation_failure(
                    f"Обновление пользователя отклонено: роль {form_values['role_name'] or 'unknown'} недоступна.",
                    entity_type="user",
                    entity_id=user.id,
                )
                flash("Выбранная роль недоступна.", "danger")
            elif user.id == current_user.id and not form_values["active"]:
                log_validation_failure(
                    "Попытка деактивировать текущего администратора через форму редактирования.",
                    entity_type="user",
                    entity_id=user.id,
                )
                flash("Нельзя деактивировать собственную учетную запись.", "warning")
            elif (
                get_user_role_name(user) == ROLE_ADMIN
                and (role.name != ROLE_ADMIN or not form_values["active"])
                and count_active_admins(exclude_user_id=user.id) == 0
            ):
                log_validation_failure(
                    "Попытка удалить или деактивировать последнего активного администратора.",
                    entity_type="user",
                    entity_id=user.id,
                )
                flash("Нельзя удалить или деактивировать последнего активного администратора.", "warning")
            else:
                user.username = form_values["username"]
                user.email = form_values["email"]
                user.role = role
                user.active = form_values["active"]
                db.session.commit()
                log_action(
                    "admin_user_updated",
                    entity_type="user",
                    entity_id=user.id,
                    details=f"Обновлен пользователь {user.id} ({user.username})",
                )
                flash("Пользователь успешно обновлен.", "success")

                if user.id == current_user.id and get_user_role_name(user) != ROLE_ADMIN:
                    return redirect(url_for(get_home_endpoint_for_user(current_user)))
                return redirect(url_for("admin_users"))

    return render_template(
        "admin_user_form.html",
        roles=roles,
        user=user,
        form_values=form_values,
        editing=True,
    )


@app.route("/admin/users/<int:user_id>/reset-password", methods=["POST"])
@login_required
@roles_required(ROLE_ADMIN, message="Сбрасывать пароли могут только администраторы.")
def admin_user_reset_password(user_id):
    user = User.query.filter_by(id=user_id).first_or_404()
    password = request.form.get("new_password", "")
    confirm_password = request.form.get("confirm_password", "")
    password_error = validate_password_submission(
        password,
        confirm_password,
        entity_type="user",
        entity_id=user.id,
    )

    if password_error:
        if password_error == "Пароль и подтверждение не совпадают.":
            log_validation_failure(password_error, entity_type="user", entity_id=user.id)
        flash(password_error, "danger")
        return redirect(url_for("admin_user_edit", user_id=user.id))

    user.password_hash = generate_password_hash(password)
    user.password_change_required = False
    db.session.commit()
    log_action(
        "admin_user_password_reset",
        entity_type="user",
        entity_id=user.id,
        details=f"Сброшен пароль для пользователя {user.id} ({user.username})",
    )
    flash("Пароль успешно сброшен.", "success")
    return redirect(url_for("admin_user_edit", user_id=user.id))


@app.route("/admin/users/<int:user_id>/deactivate", methods=["POST"])
@login_required
@roles_required(ROLE_ADMIN, message="Деактивировать пользователей могут только администраторы.")
def admin_user_deactivate(user_id):
    user = User.query.options(selectinload(User.role)).filter_by(id=user_id).first_or_404()

    if user.id == current_user.id:
        flash("Нельзя деактивировать собственную учетную запись.", "warning")
        return redirect(url_for("admin_users"))
    if is_last_active_admin(user):
        flash("Нельзя деактивировать последнего активного администратора.", "warning")
        return redirect(url_for("admin_users"))
    if not user_is_active(user):
        flash("Этот пользователь уже неактивен.", "info")
        return redirect(url_for("admin_users"))

    user.active = False
    db.session.commit()
    log_action(
        "admin_user_deactivated",
        entity_type="user",
        entity_id=user.id,
        details=f"Деактивирован пользователь {user.id} ({user.username})",
    )
    flash("Пользователь успешно деактивирован.", "success")
    return redirect(url_for("admin_users"))


@app.route("/admin/users/<int:user_id>/delete", methods=["POST"])
@login_required
@roles_required(ROLE_ADMIN, message="Удалять пользователей могут только администраторы.")
def admin_user_delete(user_id):
    user = User.query.options(selectinload(User.role)).filter_by(id=user_id).first_or_404()

    if user.id == current_user.id:
        flash("Нельзя удалить собственную учетную запись.", "warning")
        return redirect(url_for("admin_users"))
    if is_last_active_admin(user):
        flash("Нельзя удалить последнего активного администратора.", "warning")
        return redirect(url_for("admin_users"))

    deleted_user_id = user.id
    deleted_username = user.username

    InventorySession.query.filter_by(responsible_user_id=user.id).update(
        {"responsible_user_id": None},
        synchronize_session=False,
    )
    ActivityLog.query.filter_by(user_id=user.id).update(
        {"user_id": None},
        synchronize_session=False,
    )
    db.session.delete(user)
    db.session.commit()

    log_action(
        "admin_user_deleted",
        entity_type="user",
        entity_id=deleted_user_id,
        details=f"Удален пользователь {deleted_user_id} ({deleted_username})",
    )
    flash("Пользователь успешно удален.", "success")
    return redirect(url_for("admin_users"))


@app.route("/admin/users/<int:user_id>/activate", methods=["POST"])
@login_required
@roles_required(ROLE_ADMIN, message="Активировать пользователей могут только администраторы.")
def admin_user_activate(user_id):
    user = User.query.options(selectinload(User.role)).filter_by(id=user_id).first_or_404()

    if user_is_active(user):
        flash("Этот пользователь уже активен.", "info")
        return redirect(url_for("admin_users"))

    user.active = True
    db.session.commit()
    log_action(
        "admin_user_activated",
        entity_type="user",
        entity_id=user.id,
        details=f"Активирован пользователь {user.id} ({user.username})",
    )
    flash("Пользователь успешно активирован.", "success")
    return redirect(url_for("admin_users"))


@app.route("/admin/zones")
@login_required
@roles_required(ROLE_ADMIN, message="Управление зонами хранения доступно только администраторам.")
def admin_zones():
    zones = (
        StorageZone.query.options(
            selectinload(StorageZone.copies),
            selectinload(StorageZone.inventory_sessions),
        )
        .order_by(StorageZone.id.asc())
        .all()
    )
    supports_zone_description = any(hasattr(StorageZone, attribute) for attribute in ("description", "location"))
    return render_template(
        "admin_zones.html",
        zones=zones,
        supports_zone_description=supports_zone_description,
    )


@app.route("/admin/zones/create", methods=["GET", "POST"])
@login_required
@roles_required(ROLE_ADMIN, message="Создавать зоны хранения могут только администраторы.")
def admin_zone_create():
    supports_zone_description = any(hasattr(StorageZone, attribute) for attribute in ("description", "location"))
    form_values = {"name": "", "description": ""}

    if request.method == "POST":
        form_values["name"] = request.form.get("name", "").strip()
        form_values["description"] = request.form.get("description", "").strip()

        if not form_values["name"]:
            log_validation_failure("Требуется название зоны.", entity_type="storage_zone", entity_id="create")
            flash("Укажите название зоны.", "danger")
        elif len(form_values["name"]) > MAX_ZONE_NAME_LENGTH:
            log_validation_failure(
                f"Создание зоны отклонено: название превысило {MAX_ZONE_NAME_LENGTH} символов.",
                entity_type="storage_zone",
                entity_id="create",
            )
            flash(
                f"Название зоны должно содержать не более {MAX_ZONE_NAME_LENGTH} символов.",
                "danger",
            )
        elif StorageZone.query.filter_by(name=form_values["name"]).first():
            log_validation_failure(
                f"Создание зоны отклонено: название {form_values['name']} уже существует.",
                entity_type="storage_zone",
                entity_id="create",
            )
            flash("Название зоны должно быть уникальным.", "danger")
        else:
            zone = StorageZone(name=form_values["name"])
            set_zone_description_value(zone, form_values["description"])
            db.session.add(zone)
            db.session.commit()
            log_action(
                "admin_zone_created",
                entity_type="storage_zone",
                entity_id=zone.id,
                details=f"Создана зона {zone.name}",
            )
            flash("Зона успешно создана.", "success")
            return redirect(url_for("admin_zones"))

    return render_template(
        "admin_zone_form.html",
        zone=None,
        form_values=form_values,
        editing=False,
        supports_zone_description=supports_zone_description,
    )


@app.route("/admin/zones/<int:zone_id>/edit", methods=["GET", "POST"])
@login_required
@roles_required(ROLE_ADMIN, message="Редактировать зоны хранения могут только администраторы.")
def admin_zone_edit(zone_id):
    zone = StorageZone.query.filter_by(id=zone_id).first_or_404()
    supports_zone_description = any(hasattr(StorageZone, attribute) for attribute in ("description", "location"))
    form_values = {
        "name": zone.name,
        "description": get_zone_description_value(zone),
    }

    if request.method == "POST":
        form_values["name"] = request.form.get("name", "").strip()
        form_values["description"] = request.form.get("description", "").strip()

        if not form_values["name"]:
            log_validation_failure("Требуется название зоны.", entity_type="storage_zone", entity_id=zone.id)
            flash("Укажите название зоны.", "danger")
        elif len(form_values["name"]) > MAX_ZONE_NAME_LENGTH:
            log_validation_failure(
                f"Обновление зоны отклонено: название превысило {MAX_ZONE_NAME_LENGTH} символов.",
                entity_type="storage_zone",
                entity_id=zone.id,
            )
            flash(
                f"Название зоны должно содержать не более {MAX_ZONE_NAME_LENGTH} символов.",
                "danger",
            )
        elif StorageZone.query.filter(StorageZone.name == form_values["name"], StorageZone.id != zone.id).first():
            log_validation_failure(
                f"Обновление зоны отклонено: название {form_values['name']} уже существует.",
                entity_type="storage_zone",
                entity_id=zone.id,
            )
            flash("Название зоны должно быть уникальным.", "danger")
        else:
            zone.name = form_values["name"]
            set_zone_description_value(zone, form_values["description"])
            db.session.commit()
            log_action(
                "admin_zone_updated",
                entity_type="storage_zone",
                entity_id=zone.id,
                details=f"Обновлена зона {zone.id} ({zone.name})",
            )
            flash("Зона успешно обновлена.", "success")
            return redirect(url_for("admin_zones"))

    return render_template(
        "admin_zone_form.html",
        zone=zone,
        form_values=form_values,
        editing=True,
        supports_zone_description=supports_zone_description,
    )


@app.route("/admin/zones/<int:zone_id>/delete", methods=["POST"])
@login_required
@roles_required(ROLE_ADMIN, message="Удалять зоны хранения могут только администраторы.")
def admin_zone_delete(zone_id):
    zone = (
        StorageZone.query.options(
            selectinload(StorageZone.copies),
            selectinload(StorageZone.inventory_sessions),
        )
        .filter_by(id=zone_id)
        .first_or_404()
    )
    copy_count = len(zone.copies)
    session_count = len(zone.inventory_sessions)

    if copy_count or session_count:
        reasons = []
        if copy_count:
            reasons.append(f"{copy_count} экземпляров")
        if session_count:
            reasons.append(f"{session_count} сеансов инвентаризации")
        details = f"Удаление зоны {zone.name} заблокировано, потому что с ней связаны: {', '.join(reasons)}"
        log_action(
            "admin_zone_delete_blocked",
            entity_type="storage_zone",
            entity_id=zone.id,
            details=details,
        )
        flash("Эту зону нельзя удалить, потому что с ней по-прежнему связаны экземпляры или сеансы.", "warning")
        return redirect(url_for("admin_zones"))

    zone_name = zone.name
    zone_id_value = zone.id
    db.session.delete(zone)
    db.session.commit()
    log_action(
        "admin_zone_deleted",
        entity_type="storage_zone",
        entity_id=zone_id_value,
        details=f"Удалена пустая зона {zone_name}",
    )
    flash("Зона успешно удалена.", "success")
    return redirect(url_for("admin_zones"))


@app.route("/admin/logs")
@login_required
@roles_required(ROLE_ADMIN, message="Журнал активности доступен только администраторам.")
def admin_logs():
    filters = get_activity_log_filters()
    statement = build_activity_log_statement(filters)
    logs = db.paginate(
        statement,
        page=filters["page"],
        per_page=filters["per_page"],
        error_out=False,
    )
    action_options = get_activity_log_action_options()
    log_action(
        "admin_logs_viewed",
        entity_type="activity_log",
        entity_id="list",
        details=(
            f"Открыта страница журнала активности {logs.page} "
            f"c параметрами: {describe_activity_log_filters(filters)}"
        ),
    )
    return render_template(
        "admin_logs.html",
        logs=logs,
        action_options=action_options,
        filters=filters,
    )


@app.route("/admin/logs/export.csv")
@login_required
@roles_required(ROLE_ADMIN, message="Экспортировать журнал активности могут только администраторы.")
def admin_logs_export_csv():
    filters = get_activity_log_filters()
    logs = db.session.execute(build_activity_log_statement(filters)).scalars().all()

    output = StringIO()
    writer = csv.writer(output)
    writer.writerow(
        [
            "ID",
            "Создано",
            "ID пользователя",
            "Имя пользователя",
            "Роль",
            "Действие",
            "Тип сущности",
            "ID сущности",
            "Подробности",
            "IP-адрес",
            "User-Agent",
        ]
    )
    for log_entry in logs:
        writer.writerow(
            [
                log_entry.id,
                format_datetime_value(log_entry.created_at),
                log_entry.user_id or "",
                get_activity_username_label(log_entry.username),
                get_role_label(log_entry.role) if log_entry.role else "",
                log_entry.action or "",
                get_entity_type_label(log_entry.entity_type),
                log_entry.entity_id or "",
                log_entry.details or "",
                log_entry.ip_address or "",
                log_entry.user_agent or "",
            ]
        )

    log_action(
        "admin_logs_exported",
        entity_type="activity_log",
        entity_id="csv",
        details=(
            f"Экспортировано {len(logs)} строк журнала активности "
            f"c параметрами: {describe_activity_log_filters(filters)}"
        ),
    )
    return Response(
        output.getvalue(),
        content_type="text/csv; charset=utf-8",
        headers={"Content-Disposition": 'attachment; filename="activity_logs.csv"'},
    )


@app.route("/admin/logs/stats")
@login_required
@roles_required(ROLE_ADMIN, message="Статистика журнала активности доступна только администраторам.")
def admin_log_stats():
    return render_template("admin_log_stats.html", stats=get_activity_log_stats_data())


@app.route("/create-zone", methods=["POST"])
@login_required
@roles_required(ROLE_ADMIN, message="Управление зонами хранения доступно только администраторам.")
def create_zone():
    flash("Используйте страницу управления зонами для создания и редактирования зон хранения.", "info")
    return redirect(url_for("admin_zones"))


@app.route("/api/check_rfid/<rfid>")
@login_required
@roles_required(
    ROLE_ADMIN,
    ROLE_CLERK,
    ROLE_INSPECTOR,
    message="Проверять данные RFID могут только сотрудники инвентаризации.",
)
def check_rfid(rfid):
    copy = (
        Copy.query.options(
            selectinload(Copy.bibliographic_record),
            selectinload(Copy.storage_zone),
        )
        .filter_by(rfid_tag=rfid)
        .first()
    )
    if not copy:
        return jsonify({"found": False, "message": "RFID не найден."})

    return jsonify(
        {
            "found": True,
            "title": copy.bibliographic_record.title if copy.bibliographic_record else None,
            "status": normalize_copy_status(copy.status),
            "zone": copy.storage_zone.name if copy.storage_zone else None,
            "borrower_name": copy.borrower_name,
            "expected_return_at": copy.expected_return_at.isoformat()
            if copy.expected_return_at
            else None,
            "overdue": is_copy_overdue(copy),
        }
    )


@app.route("/export/session/<int:id>/xlsx")
@login_required
@roles_required(
    ROLE_ADMIN,
    ROLE_CLERK,
    ROLE_INSPECTOR,
    message="Экспортировать отчеты по сеансам могут только сотрудники инвентаризации.",
)
def export_session_xlsx(id):
    session = load_session_with_results(id)
    if not session:
        abort(404)

    try:
        workbook = create_session_export_workbook(session)
        log_action(
            "export_session_xlsx",
            entity_type="inventory_session",
            entity_id=session.id,
            details=f"Экспортирован сеанс инвентаризации {session.id} в формате XLSX",
        )
        return build_workbook_response(workbook, f"inventory_session_{session.id}.xlsx")
    except Exception as exc:
        return f"Не удалось сформировать XLSX-экспорт сеанса: {exc}", 500


@app.route("/export/session/<int:id>/pdf")
@login_required
@roles_required(
    ROLE_ADMIN,
    ROLE_CLERK,
    ROLE_INSPECTOR,
    message="Экспортировать отчеты по сеансам могут только сотрудники инвентаризации.",
)
def export_session_pdf(id):
    session = load_session_with_results(id)
    if not session:
        abort(404)

    try:
        pdf_buffer = create_session_export_pdf(session)
        log_action(
            "export_session_pdf",
            entity_type="inventory_session",
            entity_id=session.id,
            details=f"Экспортирован сеанс инвентаризации {session.id} в формате PDF",
        )
        return build_pdf_response(pdf_buffer, f"inventory_session_{session.id}.pdf")
    except Exception as exc:
        return f"Не удалось сформировать PDF-экспорт сеанса: {exc}", 500


@app.route("/export/all/xlsx")
@login_required
@roles_required(
    ROLE_ADMIN,
    ROLE_CLERK,
    ROLE_INSPECTOR,
    message="Экспортировать отчеты могут только сотрудники инвентаризации.",
)
def export_all_xlsx():
    try:
        workbook = create_all_results_export_workbook()
        log_action(
            "export_all_xlsx",
            entity_type="export",
            entity_id="all",
            details="Экспортированы все результаты инвентаризации в формате XLSX",
        )
        return build_workbook_response(workbook, "inventory_all_results.xlsx")
    except Exception as exc:
        return f"Не удалось сформировать XLSX-экспорт инвентаризации: {exc}", 500


@app.route("/export/all/pdf")
@login_required
@roles_required(
    ROLE_ADMIN,
    ROLE_CLERK,
    ROLE_INSPECTOR,
    message="Экспортировать отчеты могут только сотрудники инвентаризации.",
)
def export_all_pdf():
    try:
        pdf_buffer = create_all_results_export_pdf()
        log_action(
            "export_all_pdf",
            entity_type="export",
            entity_id="all",
            details="Экспортированы все результаты инвентаризации в формате PDF",
        )
        return build_pdf_response(pdf_buffer, "inventory_all_results.pdf")
    except Exception as exc:
        return f"Не удалось сформировать PDF-экспорт инвентаризации: {exc}", 500


@app.route("/reports/download/<int:id>")
@login_required
@roles_required(
    ROLE_ADMIN,
    ROLE_CLERK,
    ROLE_INSPECTOR,
    message="Скачивать отчеты могут только сотрудники инвентаризации.",
)
def download_report(id):
    report = Report.query.filter_by(id=id).first()
    if not report:
        flash("В этом компактном демо сохраненные файлы отчетов не используются. Используйте экспорт в XLSX или PDF.", "info")
        return redirect(url_for("reports"))

    flash(
        f"Метаданные для отчета #{report.id} сохранены, но в этом компактном демо используются только живые выгрузки XLSX и PDF.",
        "info",
    )
    return redirect(url_for("reports"))


@app.route("/reports/generate/summary")
@login_required
@roles_required(
    ROLE_ADMIN,
    ROLE_CLERK,
    ROLE_INSPECTOR,
    message="Формировать отчеты могут только сотрудники инвентаризации.",
)
def generate_summary_report():
    return redirect(url_for("export_all_pdf"))


@app.route("/reports/generate/losses")
@login_required
@roles_required(
    ROLE_ADMIN,
    ROLE_CLERK,
    ROLE_INSPECTOR,
    message="Формировать отчеты могут только сотрудники инвентаризации.",
)
def generate_losses_report():
    results = (
        InspectionResult.query.options(
            selectinload(InspectionResult.inventory_session).selectinload(
                InventorySession.storage_zone
            ),
            selectinload(InspectionResult.inventory_session).selectinload(
                InventorySession.responsible_user
            ),
            selectinload(InspectionResult.copy).selectinload(Copy.bibliographic_record),
        )
        .filter(InspectionResult.status.in_(RESULT_DISCREPANCY_STATUSES))
        .order_by(InspectionResult.timestamp.desc(), InspectionResult.id.desc())
        .all()
    )
    stats = {
        "found": 0,
        "rented_out": sum(1 for result in results if result.status == "rented_out"),
        "missing": sum(1 for result in results if result.status == "missing"),
        "misplaced": sum(1 for result in results if result.status == "misplaced"),
        "unknown": sum(1 for result in results if result.status == "unknown"),
        "total_sessions": InventorySession.query.count(),
    }
    return render_template(
        "inspection_results.html",
        results=results,
        stats=stats,
        selected_status="",
        printable=True,
        hide_filters=True,
        report_title="Список расхождений",
        report_intro="Используйте диалог печати браузера, чтобы распечатать этот список расхождений или сохранить его как PDF.",
    )


@app.route("/reports/generate/losses/pdf")
@login_required
@roles_required(
    ROLE_ADMIN,
    ROLE_CLERK,
    ROLE_INSPECTOR,
    message="Формировать отчеты могут только сотрудники инвентаризации.",
)
def generate_losses_pdf():
    return generate_losses_report()


@app.route("/reports/rfid/<zone>")
@login_required
@roles_required(
    ROLE_ADMIN,
    ROLE_CLERK,
    ROLE_INSPECTOR,
    message="Открывать RFID-отчеты могут только сотрудники инвентаризации.",
)
def rfid_report(zone):
    storage_zone = StorageZone.query.filter_by(name=zone).first_or_404()
    copies = (
        Copy.query.options(
            selectinload(Copy.bibliographic_record),
            selectinload(Copy.storage_zone),
        )
        .filter_by(storage_zone_id=storage_zone.id)
        .order_by(Copy.id.asc())
        .all()
    )
    return render_template(
        "zone_inventory_report.html",
        printable=True,
        zone=storage_zone,
        copies=copies,
        report_title=f"Экземпляры по зоне: {storage_zone.name}",
        report_intro="Используйте диалог печати браузера, чтобы распечатать этот отчет по зоне или сохранить его как PDF.",
    )


def initialize_database():
    ensure_schema()
    ensure_roles()
    ensure_admin_user()
    sync_primary_admin_password_change_requirement()
    zone_map = seed_demo_data()
    default_zone = zone_map[DEFAULT_ZONES[0]]
    default_user = (
        User.query.filter_by(username=app.config["SEEDED_ADMIN_USERNAME"]).first()
        or User.query.order_by(User.id.asc()).first()
    )
    normalize_existing_data(default_zone, default_user=default_user)


def ensure_database_initialized():
    global database_initialized
    if database_initialized:
        return
    with app.app_context():
        initialize_database()
    database_initialized = True


@app.before_request
def bootstrap_database():
    ensure_database_initialized()


@app.before_request
def protect_unsafe_requests_with_csrf():
    if request.method not in {"POST", "PUT", "PATCH", "DELETE"}:
        return None
    if request.endpoint == "static":
        return None

    submitted_token = request.headers.get("X-CSRFToken") or request.form.get("csrf_token")
    if validate_csrf_token(submitted_token):
        return None

    log_action(
        "csrf_failed",
        entity_type="route",
        entity_id=request.endpoint or request.path,
        details="CSRF-токен отсутствует или недействителен",
    )

    if wants_json_response():
        return jsonify({"ok": False, "error": "Недействительный CSRF-токен"}), 400

    flash("Не удалось подтвердить запрос. Попробуйте еще раз.", "danger")
    return redirect(get_csrf_failure_redirect())


@app.before_request
def require_admin_password_change():
    if not getattr(current_user, "is_authenticated", False):
        return None
    if not admin_password_change_required():
        return None
    if request.endpoint in {"admin_password_change", "logout", "static"}:
        return None

    if wants_json_response():
        return jsonify({"ok": False, "error": "Требуется смена пароля администратора."}), 403

    return redirect(url_for("admin_password_change"))


if __name__ == "__main__":
    ensure_database_initialized()
    app.run(debug=True)
