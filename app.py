from __future__ import annotations

import base64
import json
import os
import sqlite3
from datetime import date, datetime, timedelta
from functools import wraps
from io import BytesIO

from flask import Flask, flash, jsonify, redirect, render_template_string, request, send_file, session, url_for
from flask_sqlalchemy import SQLAlchemy
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from werkzeug.security import check_password_hash, generate_password_hash

BASE_DIR = os.path.abspath(os.path.dirname(__file__))
DB_PATH = os.path.join(BASE_DIR, "vets_workspace.db")
LOGO_PATH = os.path.join(BASE_DIR, "logo-vets-ee.png")


def load_logo_data_uri() -> str:
    try:
        with open(LOGO_PATH, "rb") as f:
            encoded = base64.b64encode(f.read()).decode("ascii")
        return f"data:image/png;base64,{encoded}"
    except Exception:
        return ""


LOGO_DATA_URI = load_logo_data_uri()

app = Flask(__name__)
app.config["SECRET_KEY"] = "vets_change_this_secret_key"
app.config["SQLALCHEMY_DATABASE_URI"] = f"sqlite:///{DB_PATH}"
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
app.config["MAX_CONTENT_LENGTH"] = 2 * 1024 * 1024

db = SQLAlchemy(app)


class User(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(50), unique=True, nullable=False)
    password = db.Column(db.String(200), nullable=False)
    role = db.Column(db.String(10), nullable=False, default="member")
    full_name = db.Column(db.String(120), default="")
    department = db.Column(db.String(120), default="")
    email = db.Column(db.String(120), default="")
    avatar_data = db.Column(db.Text, default="")
    bio = db.Column(db.Text, default="")
    is_active = db.Column(db.Boolean, default=True)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)


class Task(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False)
    category = db.Column(db.String(20), nullable=False, default="report")  # report | next
    title = db.Column(db.String(200), nullable=False)
    description = db.Column(db.Text, default="")
    progress = db.Column(db.Integer, default=0)
    deadline = db.Column(db.Date)
    report_date = db.Column(db.Date)
    start_date = db.Column(db.Date)
    end_date = db.Column(db.Date)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

    owner = db.relationship("User", backref="tasks")


class TaskComment(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    task_id = db.Column(db.Integer, db.ForeignKey("task.id"), nullable=False)
    user_id = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False)
    content = db.Column(db.Text, nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    task = db.relationship("Task", backref="comments")
    author = db.relationship("User")


class Notification(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False)
    title = db.Column(db.String(120), default="Thông báo")
    message = db.Column(db.String(255), nullable=False)
    link = db.Column(db.String(255), default="")
    kind = db.Column(db.String(50), default="general")
    ref_task_id = db.Column(db.Integer)
    is_read = db.Column(db.Boolean, default=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    user = db.relationship("User", backref="notifications")


class FeedPost(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False)
    kind = db.Column(db.String(20), nullable=False, default="status")  # status | image | avatar
    content = db.Column(db.Text, default="")
    image_data = db.Column(db.Text, default="")
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

    author = db.relationship("User", backref="feed_posts")


class FeedLike(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    post_id = db.Column(db.Integer, db.ForeignKey("feed_post.id"), nullable=False)
    user_id = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    post = db.relationship("FeedPost", backref="likes")
    author = db.relationship("User")


class FeedComment(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    post_id = db.Column(db.Integer, db.ForeignKey("feed_post.id"), nullable=False)
    user_id = db.Column(db.Integer, db.ForeignKey("user.id"), nullable=False)
    content = db.Column(db.Text, nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    post = db.relationship("FeedPost", backref="feed_comments")
    author = db.relationship("User")


# ---------- helpers ----------
def current_user() -> User | None:
    uid = session.get("user_id")
    return db.session.get(User, uid) if uid else None


@app.context_processor
def inject_globals():
    user = current_user()
    unread = 0
    if user:
        unread = Notification.query.filter_by(user_id=user.id, is_read=False).count()
    return {
        "session_user": user,
        "unread_count": unread,
        "today": date.today(),
        "logo_src": LOGO_DATA_URI,
        "user_avatar": avatar_src,
    }


def parse_date(value: str | None) -> date | None:
    if not value:
        return None
    try:
        return datetime.strptime(value, "%Y-%m-%d").date()
    except Exception:
        return None


ALLOWED_AVATAR_PREFIX = {"data:image/png", "data:image/jpeg", "data:image/jpg", "data:image/webp"}


def file_to_data_uri(storage) -> str:
    if not storage or not getattr(storage, "filename", ""):
        return ""
    content_type = (storage.mimetype or "").lower()
    if content_type not in {"image/png", "image/jpeg", "image/jpg", "image/webp"}:
        return ""
    raw = storage.read()
    if not raw:
        return ""
    encoded = base64.b64encode(raw).decode("ascii")
    return f"data:{content_type};base64,{encoded}"


DEFAULT_AVATAR = "data:image/svg+xml;base64," + base64.b64encode(
    b"<svg xmlns='http://www.w3.org/2000/svg' width='120' height='120'><rect width='100%' height='100%' rx='24' fill='#e2e8f0'/><circle cx='60' cy='44' r='20' fill='#94a3b8'/><rect x='24' y='74' width='72' height='28' rx='14' fill='#94a3b8'/></svg>"
).decode("ascii")


def avatar_src(user: User | None) -> str:
    if user and user.avatar_data and any(user.avatar_data.startswith(prefix) for prefix in ALLOWED_AVATAR_PREFIX):
        return user.avatar_data
    return DEFAULT_AVATAR



def feed_kind_label(post: FeedPost) -> str:
    return {
        "status": "Cập nhật trạng thái",
        "image": "Đăng ảnh",
        "avatar": "Cập nhật ảnh đại diện",
    }.get(post.kind or "status", "Bài đăng")


def feed_kind_badge(post: FeedPost) -> str:
    if post.kind == "avatar":
        return "bg-fuchsia-100 text-fuchsia-700 dark:bg-fuchsia-500/20 dark:text-fuchsia-300"
    if post.kind == "image":
        return "bg-sky-100 text-sky-700 dark:bg-sky-500/20 dark:text-sky-300"
    return "bg-emerald-100 text-emerald-700 dark:bg-emerald-500/20 dark:text-emerald-300"


def post_liked(post: FeedPost, user: User | None) -> bool:
    if not user:
        return False
    return any(l.user_id == user.id for l in getattr(post, "likes", []))


def login_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if not session.get("user_id"):
            return redirect(url_for("login"))
        return view(*args, **kwargs)

    return wrapped



def admin_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if not session.get("user_id"):
            return redirect(url_for("login"))
        if session.get("role") != "admin":
            flash("Bạn không có quyền truy cập chức năng này.", "error")
            return redirect(url_for("report_tasks"))
        return view(*args, **kwargs)

    return wrapped



def member_required(view):
    @wraps(view)
    def wrapped(*args, **kwargs):
        if not session.get("user_id"):
            return redirect(url_for("login"))
        if session.get("role") != "member":
            flash("Admin chỉ quản lý dashboard và thành viên.", "error")
            return redirect(url_for("dashboard"))
        return view(*args, **kwargs)

    return wrapped



def can_view_task(user: User | None, task: Task) -> bool:
    if not user or not task:
        return False
    return user.role == "admin" or task.user_id == user.id



def status_of_task(task: Task) -> str:
    today = date.today()
    if task.category == "next":
        start = task.start_date or today
        end = task.end_date or task.deadline or start
        if task.progress >= 100:
            return "Hoàn thành"
        if start > today:
            return "Chưa triển khai"
        if end < today:
            return "Quá kế hoạch"
        return "Đang triển khai"
    if task.progress >= 100:
        return "Hoàn thành"
    if task.deadline and task.deadline < today:
        return "Trễ hạn"
    return "Đang thực hiện"



def task_badge_class(task: Task) -> str:
    status = status_of_task(task)
    if status == "Hoàn thành":
        return "bg-emerald-100 text-emerald-700 dark:bg-emerald-500/20 dark:text-emerald-300"
    if status in {"Trễ hạn", "Quá kế hoạch"}:
        return "bg-red-100 text-red-700 dark:bg-red-500/20 dark:text-red-300"
    if status == "Chưa triển khai":
        return "bg-sky-100 text-sky-700 dark:bg-sky-500/20 dark:text-sky-300"
    return "bg-amber-100 text-amber-700 dark:bg-amber-500/20 dark:text-amber-300"



def task_time_label(task: Task) -> str:
    if task.category == "next":
        start = task.start_date.strftime("%d/%m/%Y") if task.start_date else ""
        end = (task.end_date or task.deadline).strftime("%d/%m/%Y") if (task.end_date or task.deadline) else ""
        return f"Triển khai: {start} - {end}" if start or end else "Chưa có thời gian triển khai"
    deadline = task.deadline.strftime("%d/%m/%Y") if task.deadline else ""
    report_date = task.report_date.strftime("%d/%m/%Y") if task.report_date else ""
    return f"Ngày báo cáo: {report_date} • Deadline: {deadline}" if deadline or report_date else ""



def period_bounds(day_value: date | None, month_value: str, year_value: int | None):
    if day_value:
        return day_value, day_value
    if month_value:
        try:
            start = datetime.strptime(month_value + "-01", "%Y-%m-%d").date()
            if start.month == 12:
                end = date(start.year + 1, 1, 1) - timedelta(days=1)
            else:
                end = date(start.year, start.month + 1, 1) - timedelta(days=1)
            return start, end
        except Exception:
            return None, None
    if year_value:
        return date(year_value, 1, 1), date(year_value, 12, 31)
    return None, None



def filter_reports(member_id=None, department="", day_value=None, month_value="", year_value=None):
    query = Task.query.join(User, Task.user_id == User.id).filter(Task.category == "report", User.role == "member")
    if member_id:
        query = query.filter(Task.user_id == member_id)
    if department:
        query = query.filter(User.department == department)
    start, end = period_bounds(day_value, month_value, year_value)
    if start and end:
        query = query.filter(Task.report_date >= start, Task.report_date <= end)
    return query.order_by(Task.report_date.desc(), Task.created_at.desc())



def filter_next_tasks(member_id=None, department="", day_value=None, month_value="", year_value=None):
    query = Task.query.join(User, Task.user_id == User.id).filter(Task.category == "next", User.role == "member")
    if member_id:
        query = query.filter(Task.user_id == member_id)
    if department:
        query = query.filter(User.department == department)
    start, end = period_bounds(day_value, month_value, year_value)
    if start and end:
        query = query.filter(db.func.coalesce(Task.start_date, Task.report_date, Task.deadline) <= end)
        query = query.filter(db.func.coalesce(Task.end_date, Task.deadline, Task.start_date, Task.report_date) >= start)
    return query.order_by(Task.start_date.asc().nullslast(), Task.end_date.asc().nullslast(), Task.created_at.desc())



def create_notification(user_id: int, title: str, message: str, link: str = "", kind: str = "general", ref_task_id: int | None = None):
    db.session.add(
        Notification(
            user_id=user_id,
            title=title[:120],
            message=message[:255],
            link=link[:255] if link else "",
            kind=kind,
            ref_task_id=ref_task_id,
            is_read=False,
        )
    )



def ensure_deadline_notifications(user: User | None):
    if not user or user.role != "member":
        return
    today = date.today()
    tomorrow = today + timedelta(days=1)
    tasks = Task.query.filter_by(user_id=user.id, category="report").all()
    for task in tasks:
        if task.progress >= 100:
            continue
        if task.deadline == tomorrow:
            exists = Notification.query.filter_by(user_id=user.id, kind="deadline_tomorrow", ref_task_id=task.id).first()
            if not exists:
                create_notification(
                    user.id,
                    "Sắp tới hạn",
                    f"Báo cáo '{task.title}' sẽ đến hạn vào ngày mai.",
                    url_for("task_detail", task_id=task.id),
                    kind="deadline_tomorrow",
                    ref_task_id=task.id,
                )
        if task.deadline and task.deadline < today:
            exists = Notification.query.filter_by(user_id=user.id, kind="deadline_overdue", ref_task_id=task.id).first()
            if not exists:
                create_notification(
                    user.id,
                    "Quá hạn",
                    f"Báo cáo '{task.title}' đã quá hạn.",
                    url_for("task_detail", task_id=task.id),
                    kind="deadline_overdue",
                    ref_task_id=task.id,
                )
    db.session.commit()



def ensure_sqlite_columns():
    conn = sqlite3.connect(DB_PATH)
    cur = conn.cursor()

    def table_exists(name: str) -> bool:
        cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name=?", (name,))
        return cur.fetchone() is not None

    def columns(name: str) -> set[str]:
        if not table_exists(name):
            return set()
        cur.execute(f"PRAGMA table_info({name})")
        return {row[1] for row in cur.fetchall()}

    if table_exists("user"):
        user_cols = columns("user")
        if "full_name" not in user_cols:
            cur.execute("ALTER TABLE user ADD COLUMN full_name VARCHAR(120) DEFAULT ''")
        if "department" not in user_cols:
            cur.execute("ALTER TABLE user ADD COLUMN department VARCHAR(120) DEFAULT ''")
        if "email" not in user_cols:
            cur.execute("ALTER TABLE user ADD COLUMN email VARCHAR(120) DEFAULT ''")
        if "avatar_data" not in user_cols:
            cur.execute("ALTER TABLE user ADD COLUMN avatar_data TEXT DEFAULT ''")
        if "bio" not in user_cols:
            cur.execute("ALTER TABLE user ADD COLUMN bio TEXT DEFAULT ''")
        if "is_active" not in user_cols:
            cur.execute("ALTER TABLE user ADD COLUMN is_active BOOLEAN DEFAULT 1")
        if "created_at" not in user_cols:
            cur.execute("ALTER TABLE user ADD COLUMN created_at DATETIME")
        cur.execute("UPDATE user SET full_name = COALESCE(NULLIF(full_name, ''), username)")
        cur.execute("UPDATE user SET department = COALESCE(department, '')")
        cur.execute("UPDATE user SET email = COALESCE(email, '')")
        cur.execute("UPDATE user SET avatar_data = COALESCE(avatar_data, '')")
        cur.execute("UPDATE user SET bio = COALESCE(bio, '')")
        cur.execute("UPDATE user SET is_active = COALESCE(is_active, 1)")

    if table_exists("task"):
        task_cols = columns("task")
        if "category" not in task_cols:
            cur.execute("ALTER TABLE task ADD COLUMN category VARCHAR(20) DEFAULT 'report'")
        if "description" not in task_cols:
            cur.execute("ALTER TABLE task ADD COLUMN description TEXT DEFAULT ''")
        if "report_date" not in task_cols:
            cur.execute("ALTER TABLE task ADD COLUMN report_date DATE")
        if "start_date" not in task_cols:
            cur.execute("ALTER TABLE task ADD COLUMN start_date DATE")
        if "end_date" not in task_cols:
            cur.execute("ALTER TABLE task ADD COLUMN end_date DATE")
        if "updated_at" not in task_cols:
            cur.execute("ALTER TABLE task ADD COLUMN updated_at DATETIME")
        cur.execute("UPDATE task SET category = COALESCE(category, 'report')")
        cur.execute("UPDATE task SET description = COALESCE(description, '')")
        cur.execute("UPDATE task SET report_date = COALESCE(report_date, date(created_at), date('now'))")
        cur.execute("UPDATE task SET end_date = COALESCE(end_date, deadline) WHERE category='next'")
        cur.execute("UPDATE task SET start_date = COALESCE(start_date, report_date, deadline) WHERE category='next'")

    if table_exists("notification"):
        notification_cols = columns("notification")
        if "title" not in notification_cols:
            cur.execute("ALTER TABLE notification ADD COLUMN title VARCHAR(120) DEFAULT 'Thông báo'")
        if "kind" not in notification_cols:
            cur.execute("ALTER TABLE notification ADD COLUMN kind VARCHAR(50) DEFAULT 'general'")
        if "ref_task_id" not in notification_cols:
            cur.execute("ALTER TABLE notification ADD COLUMN ref_task_id INTEGER")
        cur.execute("UPDATE notification SET title = COALESCE(title, 'Thông báo')")
        cur.execute("UPDATE notification SET kind = COALESCE(kind, 'general')")

    conn.commit()
    conn.close()



def ensure_admin():
    admin = User.query.filter_by(username="admin").first()
    if not admin:
        admin = User(
            username="admin",
            password=generate_password_hash("123456"),
            role="admin",
            full_name="Quản trị viên",
            department="Admin",
            is_active=True,
        )
        db.session.add(admin)
        db.session.commit()


# ---------- templates ----------
FLASH_BLOCK = """
{% with messages = get_flashed_messages(with_categories=true) %}
  {% if messages %}
    <div id=\"toastContainer\" class=\"pointer-events-none fixed right-4 top-4 z-[80] space-y-3 sm:right-6 sm:top-6\">
      {% for category, message in messages %}
        <div data-toast class=\"toast-item min-w-[280px] max-w-md rounded-2xl border px-4 py-3 text-sm shadow-2xl backdrop-blur-xl {{ 'border-red-200 bg-red-50/95 text-red-700' if category == 'error' else 'border-emerald-200 bg-emerald-50/95 text-emerald-700' }}\">{{ message }}</div>
      {% endfor %}
    </div>
  {% endif %}
{% endwith %}
"""


BASE_HTML = """
<!DOCTYPE html>
<html lang=\"vi\" class=\"h-full\">
<head>
  <meta charset=\"UTF-8\">
  <meta name=\"viewport\" content=\"width=device-width, initial-scale=1.0\">
  <title>{{ page_title or 'VETS Workspace' }}</title>
  <script src=\"https://cdn.tailwindcss.com\"></script>
  <script src=\"https://cdn.jsdelivr.net/npm/chart.js\"></script>
  <style>
    html, body { min-height: 100%; }
    .toast-item { animation: toastIn .35s ease-out both; transition: transform .45s ease, opacity .45s ease, filter .45s ease; }
    .toast-out { opacity: 0; transform: translateY(-8px) scale(.94); filter: blur(10px); }
    .live-popup { animation: toastIn .35s ease-out both; transition: transform .45s ease, opacity .45s ease, filter .45s ease; }
    .live-popup-out { opacity: 0; transform: translateY(8px) scale(.94); filter: blur(10px); }
    @keyframes toastIn { from { opacity: 0; transform: translateY(-10px) scale(.96); filter: blur(6px);} to { opacity: 1; transform: translateY(0) scale(1); filter: blur(0);} }
    html.pastel body { background: linear-gradient(180deg, #fff7fb 0%, #fff1f7 50%, #fde7f3 100%) !important; color: #4b2441 !important; }
    html.pastel .bg-white, html.pastel .bg-white\\/85, html.pastel .bg-white\\/90 { background-color: rgba(255,250,253,.95) !important; }
    html.pastel .bg-slate-50 { background-color: #fdf2f8 !important; }
    html.pastel .bg-slate-100 { background-color: #fce7f3 !important; }
    html.pastel .bg-slate-800, html.pastel .bg-slate-900, html.pastel .bg-slate-950 { background-color: #fff7fb !important; }
    html.pastel .text-slate-800, html.pastel .text-slate-100 { color: #4b2441 !important; }
    html.pastel .text-slate-500, html.pastel .text-slate-400 { color: #9d5d7f !important; }
    html.pastel .border-slate-200, html.pastel .border-slate-300, html.pastel .border-slate-700, html.pastel .border-slate-800 { border-color: #f3c7da !important; }
    html.pastel .bg-blue-600, html.pastel .bg-emerald-600 { background-color: #ec4899 !important; }
    html.pastel .hover\\:bg-blue-700:hover, html.pastel .hover\\:bg-emerald-700:hover { background-color: #db2777 !important; }
    html.pastel .text-blue-600 { color: #db2777 !important; }
    html.pastel .bg-slate-950\\/50 { background-color: rgba(88,28,63,.35) !important; }
    html.pastel .theme-btn.active-theme { background-color: #ec4899 !important; color: white !important; }
  </style>
  <script>
    tailwind.config = { darkMode: 'class' };
    let notificationSeenIds = new Set();
    let notificationPoller = null;
    let notificationModalOpen = false;

    function applyTheme() {
      const saved = localStorage.getItem('vets-theme') || 'light';
      document.documentElement.classList.remove('dark', 'pastel');
      if (saved === 'dark') document.documentElement.classList.add('dark');
      if (saved === 'pastel') document.documentElement.classList.add('pastel');
      document.querySelectorAll('[data-theme-btn]').forEach(btn => btn.classList.toggle('active-theme', btn.dataset.themeBtn === saved));
    }
    function setTheme(theme) { localStorage.setItem('vets-theme', theme); applyTheme(); }
    function initToasts() {
      document.querySelectorAll('[data-toast]').forEach((toast, idx) => {
        setTimeout(() => { toast.classList.add('toast-out'); setTimeout(() => toast.remove(), 500); }, 2300 + idx * 180);
      });
    }
    function updateNotificationBadge(count) {
      const badge = document.getElementById('notificationBadge');
      if (badge) badge.textContent = String(count || 0);
    }
    function escapeHtml(text) {
      const div = document.createElement('div');
      div.textContent = text || '';
      return div.innerHTML;
    }
    function showLivePopup(item) {
      const container = document.getElementById('livePopupContainer');
      if (!container || !item) return;
      const popup = document.createElement('div');
      popup.className = 'live-popup pointer-events-auto min-w-[300px] max-w-md rounded-3xl border border-blue-200 bg-white/95 p-4 shadow-2xl backdrop-blur dark:border-slate-700 dark:bg-slate-900/95';
      const link = item.link ? `<button type=\"button\" onclick=\"markNotificationRead(${item.id}, '${item.link}')\" class=\"mt-3 inline-flex rounded-xl bg-blue-600 px-3 py-2 text-xs font-semibold text-white hover:bg-blue-700\">Mở chi tiết</button>` : '';
      popup.innerHTML = `<div class=\"flex items-start justify-between gap-3\"><div><div class=\"text-xs font-semibold uppercase tracking-wide text-blue-600\">${escapeHtml(item.title || 'Thông báo mới')}</div><div class=\"mt-1 text-sm font-medium whitespace-pre-line\">${escapeHtml(item.message)}</div><div class=\"mt-1 text-xs text-slate-500 dark:text-slate-400\">${escapeHtml(item.created_at || '')}</div>${link}</div><button type=\"button\" class=\"rounded-xl bg-slate-100 px-2 py-1 text-xs dark:bg-slate-800\" onclick=\"this.parentElement.parentElement.remove()\">✕</button></div>`;
      container.prepend(popup);
      setTimeout(() => { popup.classList.add('live-popup-out'); setTimeout(() => popup.remove(), 500); }, 5200);
    }
    function renderNotificationItems(items) {
      const body = document.getElementById('notificationBody');
      if (!body) return;
      if (!items.length) {
        body.innerHTML = '<div class=\"rounded-2xl bg-slate-50 p-4 text-sm text-slate-500 dark:bg-slate-800 dark:text-slate-400\">Không có thông báo.</div>';
        return;
      }
      body.innerHTML = items.map(item => {
        const status = item.is_read ? '<span class=\"inline-flex items-center gap-2 rounded-full bg-slate-100 px-3 py-1 text-xs text-slate-500 dark:bg-slate-800 dark:text-slate-300\">✓ Đã xem</span>' : '<span class=\"inline-flex items-center gap-2 rounded-full bg-rose-100 px-3 py-1 text-xs font-semibold text-rose-700 dark:bg-rose-500/20 dark:text-rose-300\">● Chưa xem</span>';
        const viewBtn = item.link ? `<button type=\"button\" onclick=\"markNotificationRead(${item.id}, '${item.link}')\" class=\"rounded-xl bg-blue-600 px-3 py-2 text-xs font-semibold text-white hover:bg-blue-700\">Mở chi tiết</button>` : '';
        const readBtn = item.is_read ? '' : `<button type=\"button\" onclick=\"markNotificationRead(${item.id}, '')\" class=\"rounded-xl bg-slate-100 px-3 py-2 text-xs font-semibold dark:bg-slate-800\">Đánh dấu đã xem</button>`;
        return `<div class=\"rounded-2xl border border-slate-200 p-4 dark:border-slate-700\"><div class=\"flex flex-wrap items-start justify-between gap-3\"><div><div class=\"text-sm font-semibold\">${escapeHtml(item.title || 'Thông báo')}</div><div class=\"mt-2 text-sm whitespace-pre-line\">${escapeHtml(item.message)}</div><div class=\"mt-2 text-xs text-slate-500 dark:text-slate-400\">${escapeHtml(item.created_at || '')}</div></div>${status}</div><div class=\"mt-3 flex flex-wrap gap-2\">${viewBtn}${readBtn}</div></div>`;
      }).join('');
    }
    function closeNotifications() {
      const modal = document.getElementById('notificationModal');
      if (modal) modal.classList.add('hidden');
      notificationModalOpen = false;
    }
    function openNotifications() {
      fetch('/notifications')
        .then(r => r.json())
        .then(data => {
          renderNotificationItems(data.items || []);
          updateNotificationBadge(data.count || 0);
          const modal = document.getElementById('notificationModal');
          if (modal) modal.classList.remove('hidden');
          notificationModalOpen = true;
        }).catch(() => alert('Không tải được thông báo.'));
    }
    function markNotificationRead(id, link) {
      fetch(`/notifications/${id}/read`, {method: 'POST'})
        .then(r => r.json())
        .then(data => {
          updateNotificationBadge(data.count || 0);
          return fetch('/notifications');
        })
        .then(r => r.json())
        .then(data => {
          renderNotificationItems(data.items || []);
          if (link) window.location.href = link;
        }).catch(() => { if (link) window.location.href = link; });
    }
    function syncNotificationState(data, showPopup) {
      const items = data.items || [];
      updateNotificationBadge(data.count || 0);
      items.forEach(item => {
        const key = String(item.id);
        if (!notificationSeenIds.has(key)) {
          notificationSeenIds.add(key);
          if (showPopup && !item.is_read) showLivePopup(item);
        }
      });
    }
    function bootstrapNotifications() {
      if (!document.getElementById('notificationBadge')) return;
      fetch('/notifications').then(r => r.json()).then(data => {
        (data.items || []).forEach(item => notificationSeenIds.add(String(item.id)));
        updateNotificationBadge(data.count || 0);
      }).catch(() => {});
      if (notificationPoller) clearInterval(notificationPoller);
      notificationPoller = setInterval(() => {
        if (notificationModalOpen) return;
        fetch('/notifications').then(r => r.json()).then(data => syncNotificationState(data, true)).catch(() => {});
      }, 6000);
    }
    window.addEventListener('DOMContentLoaded', () => { applyTheme(); initToasts(); bootstrapNotifications(); });
  </script>
</head>
<body class=\"h-full bg-slate-100 text-slate-800 dark:bg-slate-950 dark:text-slate-100\">
  """ + FLASH_BLOCK + """
  {% if session_user %}
  <aside class=\"fixed inset-y-0 left-0 z-20 hidden w-72 border-r border-slate-200 bg-white/90 p-6 shadow-2xl backdrop-blur dark:border-slate-800 dark:bg-slate-900/90 lg:block\">
    <div class=\"mb-6 rounded-3xl border border-slate-200 bg-white p-4 dark:border-slate-800 dark:bg-slate-900\">
      {% if logo_src %}
        <img src=\"{{ logo_src }}\" alt=\"VETS Energy and Environment\" class=\"w-full object-contain\">
      {% else %}
        <div class=\"text-lg font-bold text-blue-600\">VETS Energy and Environment</div>
      {% endif %}
    </div>
    <div class=\"mb-6 flex items-center gap-3 rounded-2xl bg-slate-100 p-4 dark:bg-slate-800\">
      <img src=\"{{ user_avatar(session_user) }}\" alt=\"avatar\" class=\"h-14 w-14 rounded-2xl object-cover\">
      <div>
        <div class=\"font-semibold\">{{ session_user.full_name or session_user.username }}</div>
        <div class=\"text-sm text-slate-500 dark:text-slate-400\">{{ 'Quản trị viên' if session_user.role == 'admin' else 'Thành viên' }}</div>
        <div class=\"text-xs text-slate-500 dark:text-slate-400\">{{ session_user.department or 'Chưa cập nhật bộ phận' }}</div>
      </div>
    </div>
    <nav class="space-y-2 text-sm">
      {% if session_user.role == 'admin' %}
        <a href="{{ url_for('dashboard') }}" class="block rounded-2xl px-4 py-3 {{ 'bg-blue-600 text-white' if active_page == 'dashboard' else 'hover:bg-slate-100 dark:hover:bg-slate-800' }}">📊 Dashboard</a>
        <a href="{{ url_for('member_management') }}" class="block rounded-2xl px-4 py-3 {{ 'bg-blue-600 text-white' if active_page == 'members' else 'hover:bg-slate-100 dark:hover:bg-slate-800' }}">👥 Quản lý thành viên</a>
      {% else %}
        <a href="{{ url_for('report_tasks') }}" class="block rounded-2xl px-4 py-3 {{ 'bg-blue-600 text-white' if active_page == 'report' else 'hover:bg-slate-100 dark:hover:bg-slate-800' }}">📋 Báo cáo công việc</a>
        <a href="{{ url_for('next_tasks') }}" class="block rounded-2xl px-4 py-3 {{ 'bg-blue-600 text-white' if active_page == 'next' else 'hover:bg-slate-100 dark:hover:bg-slate-800' }}">🗓️ Công việc tiếp theo</a>
      {% endif %}
      <a href="{{ url_for('newfeed') }}" class="block rounded-2xl px-4 py-3 {{ 'bg-blue-600 text-white' if active_page == 'newfeed' else 'hover:bg-slate-100 dark:hover:bg-slate-800' }}">📰 Newfeed</a>
      <a href="{{ url_for('profile') }}" class="block rounded-2xl px-4 py-3 {{ 'bg-blue-600 text-white' if active_page == 'profile' else 'hover:bg-slate-100 dark:hover:bg-slate-800' }}">👤 Trang cá nhân</a>
      <a href="{{ url_for('account') }}" class="block rounded-2xl px-4 py-3 {{ 'bg-blue-600 text-white' if active_page == 'account' else 'hover:bg-slate-100 dark:hover:bg-slate-800' }}">⚙️ Tài khoản</a>
      <a href="{{ url_for('logout') }}" class="block rounded-2xl px-4 py-3 hover:bg-slate-100 dark:hover:bg-slate-800">🚪 Đăng xuất</a>
    </nav>
  </aside>
  {% endif %}
  <div class=\"{% if session_user %}lg:ml-72{% endif %}\">
    {% if session_user %}
    <header class=\"sticky top-0 z-10 border-b border-slate-200 bg-white/85 px-4 py-4 backdrop-blur dark:border-slate-800 dark:bg-slate-900/85 sm:px-6\">
      <div class=\"mx-auto flex max-w-7xl items-center justify-between gap-4\">
        <div>
          <div class="text-lg font-semibold">{{ header_title or 'VETS Internal Workspace' }}</div>
          {% if header_subtitle %}
          <div class="text-sm text-slate-500 dark:text-slate-400">{{ header_subtitle }}</div>
          {% endif %}
        </div>
        <div class=\"flex items-center gap-2 sm:gap-3\">
          <button onclick=\"openNotifications()\" class=\"rounded-2xl bg-slate-100 px-4 py-2 text-sm dark:bg-slate-800\">🔔 <span id=\"notificationBadge\">{{ unread_count }}</span></button>
          <div class=\"flex items-center gap-2 rounded-2xl bg-slate-100 p-1 dark:bg-slate-800\">
            <button data-theme-btn=\"light\" data-theme-btn=\"light\" onclick=\"setTheme('light')\" class=\"theme-btn rounded-xl px-3 py-2 text-xs font-semibold\">☀️</button>
            <button data-theme-btn=\"dark\" data-theme-btn=\"dark\" onclick=\"setTheme('dark')\" class=\"theme-btn rounded-xl px-3 py-2 text-xs font-semibold\">🌙</button>
            <button data-theme-btn=\"pastel\" data-theme-btn=\"pastel\" onclick=\"setTheme('pastel')\" class=\"theme-btn rounded-xl px-3 py-2 text-xs font-semibold\">🌸</button>
          </div>
        </div>
      </div>
    </header>
    {% endif %}
    __CONTENT__
  </div>

  <div id=\"livePopupContainer\" class=\"pointer-events-none fixed bottom-4 right-4 z-[70] space-y-3 sm:bottom-6 sm:right-6\"></div>

  <div id=\"notificationModal\" class=\"fixed inset-0 z-50 hidden bg-slate-950/50 px-4 py-8\" onclick=\"if(event.target===this) closeNotifications()\">
    <div class=\"mx-auto max-w-2xl rounded-[28px] bg-white p-6 shadow-2xl dark:bg-slate-900\">
      <div class=\"mb-4 flex items-center justify-between gap-4\">
        <div>
          <h3 class="text-xl font-bold">Thông báo</h3>
        </div>
        <button onclick=\"closeNotifications()\" class=\"rounded-2xl bg-slate-100 px-4 py-2 text-sm dark:bg-slate-800\">Đóng</button>
      </div>
      <div id=\"notificationBody\" class=\"max-h-[70vh] space-y-3 overflow-y-auto\"></div>
    </div>
  </div>
</body>
</html>
"""


LOGIN_HTML = BASE_HTML.replace(
    "__CONTENT__",
    """
<div class=\"flex min-h-screen items-center justify-center px-4 py-10\">
  <div class=\"w-full max-w-md rounded-[28px] bg-white p-8 shadow-2xl dark:bg-slate-900\">
    <div class=\"mb-8 text-center\">
      {% if logo_src %}
        <img src=\"{{ logo_src }}\" alt=\"VETS Energy and Environment\" class=\"mx-auto mb-6 h-20 object-contain\">
      {% endif %}
      <h1 class=\"text-2xl font-bold\">VETS Task Management</h1>
    </div>
    <form method=\"post\" class=\"space-y-4\">
      <div>
        <label class=\"mb-1 block text-sm\">Tên đăng nhập</label>
        <input name=\"username\" required class=\"w-full rounded-2xl border border-slate-300 bg-white px-4 py-3 outline-none dark:border-slate-700 dark:bg-slate-800\">
      </div>
      <div>
        <label class=\"mb-1 block text-sm\">Mật khẩu</label>
        <input name=\"password\" type=\"password\" required class=\"w-full rounded-2xl border border-slate-300 bg-white px-4 py-3 outline-none dark:border-slate-700 dark:bg-slate-800\">
      </div>
      <button class=\"w-full rounded-2xl bg-blue-600 py-3 font-semibold text-white hover:bg-blue-700\">Đăng nhập</button>
    </form>
  </div>
</div>
""",
)


TASK_LIST_TEMPLATE = BASE_HTML.replace(
    "__CONTENT__",
    """
<div class=\"mx-auto max-w-7xl p-4 sm:p-6\">
  <div class=\"grid grid-cols-1 gap-6 xl:grid-cols-3\">
    <div class=\"xl:col-span-1\">
      <div class=\"rounded-[28px] bg-white p-6 shadow-xl dark:bg-slate-900\">
        <h2 class=\"mb-4 text-xl font-bold\">{{ form_title }}</h2>
        <form method=\"post\" class=\"space-y-4\">
          {% if category == 'report' %}
          <div>
            <label class=\"mb-1 block text-sm\">Ngày báo cáo</label>
            <input name=\"report_date\" type=\"date\" value=\"{{ today.strftime('%Y-%m-%d') }}\" required class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\">
          </div>
          {% endif %}
          <div>
            <label class=\"mb-1 block text-sm\">Tên công việc</label>
            <input name=\"title\" required class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\">
          </div>
          <div>
            <label class=\"mb-1 block text-sm\">Mô tả chi tiết</label>
            <textarea name=\"description\" rows=\"4\" class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\"></textarea>
          </div>
          <div>
            <label class=\"mb-1 block text-sm\">Tiến độ (%)</label>
            <input name=\"progress\" type=\"number\" min=\"0\" max=\"100\" value=\"0\" required class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\">
          </div>
          {% if category == 'report' %}
          <div>
            <label class=\"mb-1 block text-sm\">Deadline</label>
            <input name=\"deadline\" type=\"date\" required class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\">
          </div>
          {% else %}
          <div>
            <label class=\"mb-1 block text-sm\">Ngày bắt đầu triển khai</label>
            <input name=\"start_date\" type=\"date\" required class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\">
          </div>
          <div>
            <label class=\"mb-1 block text-sm\">Ngày kết thúc triển khai</label>
            <input name=\"end_date\" type=\"date\" required class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\">
          </div>
          {% endif %}
          <button class=\"w-full rounded-2xl bg-blue-600 py-3 font-semibold text-white hover:bg-blue-700\">{{ submit_label }}</button>
        </form>
      </div>
    </div>

    <div class=\"space-y-4 xl:col-span-2\">
      <div class=\"rounded-[28px] bg-white p-6 shadow-xl dark:bg-slate-900\">
        <div class=\"flex items-center justify-between gap-4\">
          <h2 class=\"text-xl font-bold\">{{ list_title }}</h2>
          <span class=\"text-sm text-slate-500 dark:text-slate-400\">{{ tasks|length }} công việc</span>
        </div>
      </div>
      {% for t in tasks %}
      <div class=\"rounded-[28px] bg-white p-6 shadow-xl dark:bg-slate-900\">
        <div class=\"flex flex-wrap items-start justify-between gap-4\">
          <div>
            <div class=\"mb-2 flex flex-wrap items-center gap-2\">
              <h3 class=\"text-lg font-bold\">{{ t.title }}</h3>
              <span class=\"rounded-full px-3 py-1 text-xs font-semibold {{ task_badge_class(t) }}\">{{ status_of_task(t) }}</span>
            </div>
            <p class=\"text-sm text-slate-500 dark:text-slate-400\">{{ task_time_label(t) }}</p>
            {% if t.description %}<p class=\"mt-2 max-w-2xl whitespace-pre-line text-sm\">{{ t.description }}</p>{% endif %}
          </div>
          <div class=\"flex flex-wrap gap-2\">
            {% if category == 'report' %}
            <a href=\"{{ url_for('task_detail', task_id=t.id) }}\" class=\"rounded-2xl bg-blue-50 px-4 py-2 text-blue-700 dark:bg-blue-500/20 dark:text-blue-300\">Bình luận</a>
            {% endif %}
            <a href=\"{{ url_for('edit_task', task_id=t.id) }}\" class=\"rounded-2xl bg-amber-50 px-4 py-2 text-amber-700 dark:bg-amber-500/20 dark:text-amber-300\">Sửa</a>
            <form method=\"post\" action=\"{{ url_for('delete_task', task_id=t.id) }}\" onsubmit=\"return confirm('Xóa công việc này?')\">
              <button class=\"rounded-2xl bg-red-50 px-4 py-2 text-red-700 dark:bg-red-500/20 dark:text-red-300\">Xóa</button>
            </form>
          </div>
        </div>
        <div class=\"mt-4\">
          <div class=\"mb-1 flex justify-between text-sm\"><span>Tiến độ</span><span>{{ t.progress }}%</span></div>
          <div class=\"h-3 overflow-hidden rounded-full bg-slate-200 dark:bg-slate-800\"><div class=\"h-3 rounded-full bg-blue-600\" style=\"width: {{ t.progress }}%\"></div></div>
        </div>
      </div>
      {% else %}
      <div class=\"rounded-[28px] bg-white p-10 text-center text-slate-500 shadow-xl dark:bg-slate-900 dark:text-slate-400\">Chưa có công việc nào.</div>
      {% endfor %}
    </div>
  </div>
</div>
""",
)


EDIT_TASK_HTML = BASE_HTML.replace(
    "__CONTENT__",
    """
<div class=\"mx-auto max-w-3xl p-4 sm:p-6\">
  <div class=\"rounded-[28px] bg-white p-6 shadow-xl dark:bg-slate-900\">
    <div class=\"mb-6 flex items-center justify-between gap-4\">
      <div>
        <h2 class=\"text-2xl font-bold\">Sửa công việc</h2>
        <p class=\"text-sm text-slate-500 dark:text-slate-400\">{{ task.title }}</p>
      </div>
      <a href=\"{{ url_for('report_tasks' if task.category == 'report' else 'next_tasks') }}\" class=\"rounded-2xl bg-slate-100 px-4 py-2 dark:bg-slate-800\">Quay lại</a>
    </div>
    <form method=\"post\" class=\"space-y-4\">
      {% if task.category == 'report' %}
      <div>
        <label class=\"mb-1 block text-sm\">Ngày báo cáo</label>
        <input name=\"report_date\" type=\"date\" value=\"{{ task.report_date.strftime('%Y-%m-%d') if task.report_date else today.strftime('%Y-%m-%d') }}\" required class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\">
      </div>
      {% endif %}
      <div>
        <label class=\"mb-1 block text-sm\">Tên công việc</label>
        <input name=\"title\" value=\"{{ task.title }}\" required class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\">
      </div>
      <div>
        <label class=\"mb-1 block text-sm\">Mô tả chi tiết</label>
        <textarea name=\"description\" rows=\"5\" class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\">{{ task.description }}</textarea>
      </div>
      <div>
        <label class=\"mb-1 block text-sm\">Tiến độ (%)</label>
        <input name=\"progress\" type=\"number\" min=\"0\" max=\"100\" value=\"{{ task.progress }}\" required class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\">
      </div>
      {% if task.category == 'report' %}
      <div>
        <label class=\"mb-1 block text-sm\">Deadline</label>
        <input name=\"deadline\" type=\"date\" value=\"{{ task.deadline.strftime('%Y-%m-%d') if task.deadline else '' }}\" required class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\">
      </div>
      {% else %}
      <div>
        <label class=\"mb-1 block text-sm\">Ngày bắt đầu triển khai</label>
        <input name=\"start_date\" type=\"date\" value=\"{{ (task.start_date or today).strftime('%Y-%m-%d') }}\" required class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\">
      </div>
      <div>
        <label class=\"mb-1 block text-sm\">Ngày kết thúc triển khai</label>
        <input name=\"end_date\" type=\"date\" value=\"{{ (task.end_date or task.deadline or today).strftime('%Y-%m-%d') }}\" required class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\">
      </div>
      {% endif %}
      <button class=\"w-full rounded-2xl bg-blue-600 py-3 font-semibold text-white hover:bg-blue-700\">Lưu thay đổi</button>
    </form>
  </div>
</div>
""",
)


TASK_DETAIL_HTML = BASE_HTML.replace(
    "__CONTENT__",
    """
<div class=\"mx-auto max-w-5xl p-4 sm:p-6\">
  <div class=\"grid grid-cols-1 gap-6 xl:grid-cols-3\">
    <div class=\"xl:col-span-1\">
      <div class=\"rounded-[28px] bg-white p-6 shadow-xl dark:bg-slate-900\">
        <div class=\"mb-2 flex flex-wrap items-center gap-2\">
          <h2 class=\"text-xl font-bold\">{{ task.title }}</h2>
          <span class=\"rounded-full px-3 py-1 text-xs font-semibold {{ task_badge_class(task) }}\">{{ status_of_task(task) }}</span>
        </div>
        <p class=\"text-sm text-slate-500 dark:text-slate-400\">Thành viên: {{ task.owner.full_name or task.owner.username }}</p>
        <p class=\"text-sm text-slate-500 dark:text-slate-400\">{{ task_time_label(task) }}</p>
        <div class=\"mt-4\">
          <div class=\"mb-1 flex justify-between text-sm\"><span>Tiến độ</span><span>{{ task.progress }}%</span></div>
          <div class=\"h-3 overflow-hidden rounded-full bg-slate-200 dark:bg-slate-800\"><div class=\"h-3 rounded-full bg-blue-600\" style=\"width: {{ task.progress }}%\"></div></div>
        </div>
        {% if task.description %}<div class=\"mt-4 whitespace-pre-line rounded-2xl bg-slate-50 p-4 text-sm dark:bg-slate-800\">{{ task.description }}</div>{% endif %}
      </div>
    </div>

    <div class=\"space-y-6 xl:col-span-2\">
      <div class=\"rounded-[28px] bg-white p-6 shadow-xl dark:bg-slate-900\">
        <h3 class=\"mb-4 text-xl font-bold\">Bình luận</h3>
        <form method=\"post\" action=\"{{ url_for('add_comment', task_id=task.id) }}\" class=\"space-y-4\">
          <textarea name=\"content\" rows=\"4\" required placeholder=\"Nhập nội dung bình luận...\" class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\"></textarea>
          <button class=\"rounded-2xl bg-blue-600 px-5 py-3 font-semibold text-white hover:bg-blue-700\">Gửi bình luận</button>
        </form>
      </div>
      <div class=\"space-y-4\">
        {% for c in comments %}
        <div class=\"rounded-[28px] bg-white p-5 shadow-xl dark:bg-slate-900\">
          <div class=\"mb-2 flex items-center justify-between gap-4\">
            <div>
              <div class=\"font-semibold\">{{ c.author.full_name or c.author.username }} {% if c.author.role == 'admin' %}<span class=\"ml-2 rounded-full bg-blue-100 px-2 py-1 text-xs text-blue-700 dark:bg-blue-500/20 dark:text-blue-300\">Admin</span>{% endif %}</div>
              <div class=\"text-xs text-slate-500 dark:text-slate-400\">{{ c.created_at.strftime('%d/%m/%Y %H:%M') }}</div>
            </div>
          </div>
          <p class=\"whitespace-pre-line text-sm\">{{ c.content }}</p>
        </div>
        {% else %}
        <div class=\"rounded-[28px] bg-white p-10 text-center text-slate-500 shadow-xl dark:bg-slate-900 dark:text-slate-400\">Chưa có bình luận nào.</div>
        {% endfor %}
      </div>
    </div>
  </div>
</div>
""",
)


DASHBOARD_HTML = BASE_HTML.replace(
    "__CONTENT__",
    """
<div class=\"mx-auto max-w-7xl space-y-6 p-4 sm:p-6\">
  <div class=\"grid grid-cols-1 gap-6 md:grid-cols-4\">
    <div class=\"rounded-[28px] bg-white p-6 shadow-xl dark:bg-slate-900\"><div class=\"text-sm text-slate-500\">Tổng báo cáo</div><div class=\"mt-2 text-3xl font-bold\">{{ total_reports }}</div></div>
    <div class=\"rounded-[28px] bg-white p-6 shadow-xl dark:bg-slate-900\"><div class=\"text-sm text-slate-500\">Công việc tiếp theo</div><div class=\"mt-2 text-3xl font-bold\">{{ total_next }}</div></div>
    <div class=\"rounded-[28px] bg-white p-6 shadow-xl dark:bg-slate-900\"><div class=\"text-sm text-slate-500\">Báo cáo đúng hạn</div><div class=\"mt-2 text-3xl font-bold\">{{ ontime_percent }}%</div></div>
    <div class=\"rounded-[28px] bg-white p-6 shadow-xl dark:bg-slate-900\"><div class=\"text-sm text-slate-500\">Báo cáo quá hạn</div><div class=\"mt-2 text-3xl font-bold\">{{ overdue_reports }}</div></div>
  </div>

  <div class=\"rounded-[28px] bg-white p-6 shadow-xl dark:bg-slate-900\">
    <div class=\"mb-4 flex flex-wrap items-center justify-between gap-3\">
      <div>
        <h2 class=\"text-xl font-bold\">Bộ lọc dữ liệu</h2>
        <p class=\"mt-1 text-sm text-slate-500 dark:text-slate-400\">Lọc theo thành viên, bộ phận, ngày, tháng hoặc năm.</p>
      </div>
      <a href=\"{{ export_url }}\" class=\"rounded-2xl bg-emerald-600 px-4 py-3 text-sm font-semibold text-white hover:bg-emerald-700\">⬇️ Xuất Excel báo cáo</a>
    </div>
    <form method=\"get\" class=\"grid grid-cols-1 gap-4 md:grid-cols-2 xl:grid-cols-5\">
      <div>
        <label class=\"mb-1 block text-sm\">Thành viên</label>
        <select name=\"member_id\" class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\">
          <option value=\"\">Tất cả thành viên</option>
          {% for member in members %}<option value=\"{{ member.id }}\" {{ 'selected' if filters.member_id == member.id else '' }}>{{ member.full_name or member.username }}</option>{% endfor %}
        </select>
      </div>
      <div>
        <label class=\"mb-1 block text-sm\">Bộ phận</label>
        <select name=\"department\" class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\">
          <option value=\"\">Tất cả bộ phận</option>
          {% for dep in departments %}<option value=\"{{ dep }}\" {{ 'selected' if filters.department == dep else '' }}>{{ dep }}</option>{% endfor %}
        </select>
      </div>
      <div>
        <label class=\"mb-1 block text-sm\">Theo ngày</label>
        <input name=\"day\" type=\"date\" value=\"{{ filters.day or '' }}\" class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\">
      </div>
      <div>
        <label class=\"mb-1 block text-sm\">Theo tháng</label>
        <input name=\"month\" type=\"month\" value=\"{{ filters.month or '' }}\" class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\">
      </div>
      <div>
        <label class=\"mb-1 block text-sm\">Theo năm</label>
        <input name=\"year\" type=\"number\" min=\"2020\" max=\"2100\" value=\"{{ filters.year or '' }}\" class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\">
      </div>
      <div class=\"md:col-span-2 xl:col-span-5 flex gap-2\">
        <button class=\"rounded-2xl bg-blue-600 px-5 py-3 font-semibold text-white hover:bg-blue-700\">Áp dụng bộ lọc</button>
        <a href=\"{{ url_for('dashboard') }}\" class=\"rounded-2xl bg-slate-100 px-5 py-3 font-semibold dark:bg-slate-800\">Xóa lọc</a>
      </div>
    </form>
  </div>

  <div class=\"rounded-[28px] bg-white p-6 shadow-xl dark:bg-slate-900\">
    <h2 class=\"mb-4 text-xl font-bold\">Leaderboard KPI</h2>
    <canvas id=\"kpiChart\" height=\"110\"></canvas>
  </div>

  <div class=\"rounded-[28px] bg-white p-6 shadow-xl dark:bg-slate-900\">
    <h2 class=\"mb-4 text-xl font-bold\">Báo cáo công việc</h2>
    <div class=\"overflow-x-auto\">
      <table class=\"min-w-full text-left text-sm\">
        <thead>
          <tr class=\"border-b border-slate-200 dark:border-slate-700\"><th class=\"py-3 pr-4\">Thành viên</th><th class=\"py-3 pr-4\">Ngày báo cáo</th><th class=\"py-3 pr-4\">Công việc</th><th class=\"py-3 pr-4\">Deadline</th><th class=\"py-3 pr-4\">Tiến độ</th><th class=\"py-3 pr-4\">Trạng thái</th><th class=\"py-3 pr-4\">Tác vụ</th></tr>
        </thead>
        <tbody>
          {% for t in recent_reports %}
          <tr class=\"border-b border-slate-100 dark:border-slate-800\">
            <td class=\"py-3 pr-4\"><a href=\"{{ url_for('member_profile', user_id=t.owner.id) }}\" class=\"font-semibold text-blue-600\">{{ t.owner.full_name or t.owner.username }}</a><div class=\"text-xs text-slate-500\">{{ t.owner.department or 'Chưa cập nhật bộ phận' }}</div></td>
            <td class=\"py-3 pr-4\">{{ t.report_date.strftime('%d/%m/%Y') if t.report_date else '' }}</td>
            <td class=\"py-3 pr-4\"><div class=\"font-medium\">{{ t.title }}</div>{% if t.description %}<div class=\"mt-1 max-w-md text-xs text-slate-500 dark:text-slate-400\">{{ t.description[:120] }}{% if t.description|length > 120 %}...{% endif %}</div>{% endif %}</td>
            <td class=\"py-3 pr-4\">{{ t.deadline.strftime('%d/%m/%Y') if t.deadline else '' }}</td>
            <td class=\"py-3 pr-4\">{{ t.progress }}%</td>
            <td class=\"py-3 pr-4\"><span class=\"rounded-full px-3 py-1 text-xs font-semibold {{ task_badge_class(t) }}\">{{ status_of_task(t) }}</span></td>
            <td class=\"py-3 pr-4\"><a href=\"{{ url_for('task_detail', task_id=t.id) }}\" class=\"rounded-xl bg-blue-50 px-3 py-2 text-xs text-blue-700 dark:bg-blue-500/20 dark:text-blue-300\">Bình luận</a></td>
          </tr>
          {% else %}
          <tr><td colspan=\"7\" class=\"py-8 text-center text-slate-500 dark:text-slate-400\">Không có dữ liệu báo cáo.</td></tr>
          {% endfor %}
        </tbody>
      </table>
    </div>
  </div>

  <div class=\"rounded-[28px] bg-white p-6 shadow-xl dark:bg-slate-900\">
    <h2 class=\"mb-4 text-xl font-bold\">Công việc tiếp theo</h2>
    <div class=\"overflow-x-auto\">
      <table class=\"min-w-full text-left text-sm\">
        <thead>
          <tr class=\"border-b border-slate-200 dark:border-slate-700\"><th class=\"py-3 pr-4\">Thành viên</th><th class=\"py-3 pr-4\">Công việc</th><th class=\"py-3 pr-4\">Bắt đầu</th><th class=\"py-3 pr-4\">Kết thúc</th><th class=\"py-3 pr-4\">Tiến độ</th><th class=\"py-3 pr-4\">Trạng thái</th></tr>
        </thead>
        <tbody>
          {% for t in next_tasks %}
          <tr class=\"border-b border-slate-100 dark:border-slate-800\">
            <td class=\"py-3 pr-4\"><a href=\"{{ url_for('member_profile', user_id=t.owner.id) }}\" class=\"font-semibold text-blue-600\">{{ t.owner.full_name or t.owner.username }}</a><div class=\"text-xs text-slate-500\">{{ t.owner.department or 'Chưa cập nhật bộ phận' }}</div></td>
            <td class=\"py-3 pr-4\"><div class=\"font-medium\">{{ t.title }}</div>{% if t.description %}<div class=\"mt-1 max-w-md text-xs text-slate-500 dark:text-slate-400\">{{ t.description[:120] }}{% if t.description|length > 120 %}...{% endif %}</div>{% endif %}</td>
            <td class=\"py-3 pr-4\">{{ t.start_date.strftime('%d/%m/%Y') if t.start_date else '' }}</td>
            <td class=\"py-3 pr-4\">{{ (t.end_date or t.deadline).strftime('%d/%m/%Y') if (t.end_date or t.deadline) else '' }}</td>
            <td class=\"py-3 pr-4\">{{ t.progress }}%</td>
            <td class=\"py-3 pr-4\"><span class=\"rounded-full px-3 py-1 text-xs font-semibold {{ task_badge_class(t) }}\">{{ status_of_task(t) }}</span></td>
          </tr>
          {% else %}
          <tr><td colspan=\"6\" class=\"py-8 text-center text-slate-500 dark:text-slate-400\">Không có dữ liệu công việc tiếp theo.</td></tr>
          {% endfor %}
        </tbody>
      </table>
    </div>
  </div>
</div>
<script>
new Chart(document.getElementById('kpiChart'), {
  type: 'bar',
  data: { labels: {{ labels|safe }}, datasets: [{ label: 'Điểm KPI', data: {{ scores|safe }}, borderRadius: 10 }] },
  options: { responsive: true, plugins: { legend: { display: false } }, scales: { y: { beginAtZero: true, max: 100 } } }
});
</script>
""",
)


MEMBERS_HTML = BASE_HTML.replace(
    "__CONTENT__",
    """
<div class=\"mx-auto max-w-7xl p-4 sm:p-6\">
  <div class=\"grid grid-cols-1 gap-6 xl:grid-cols-3\">
    <div class=\"xl:col-span-1\">
      <div class=\"rounded-[28px] bg-white p-6 shadow-xl dark:bg-slate-900\">
        <h2 class=\"mb-4 text-xl font-bold\">Thêm thành viên</h2>
        <form method=\"post\" class=\"space-y-4\">
          <input type=\"hidden\" name=\"action\" value=\"create\">
          <div><label class=\"mb-1 block text-sm\">Tên đăng nhập</label><input name=\"username\" required class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\"></div>
          <div><label class=\"mb-1 block text-sm\">Tên thành viên</label><input name=\"full_name\" required class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\"></div>
          <div><label class=\"mb-1 block text-sm\">Mật khẩu</label><input name=\"password\" type=\"password\" required class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\"></div>
          <div><label class=\"mb-1 block text-sm\">Bộ phận</label><input name=\"department\" class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\"></div>
          <button class=\"w-full rounded-2xl bg-blue-600 py-3 font-semibold text-white hover:bg-blue-700\">Tạo tài khoản</button>
        </form>
      </div>
    </div>

    <div class=\"space-y-4 xl:col-span-2\">
      <div class=\"rounded-[28px] bg-white p-6 shadow-xl dark:bg-slate-900\"><h2 class=\"text-xl font-bold\">Danh sách thành viên</h2></div>
      {% for member in members %}
      <div class=\"rounded-[28px] bg-white p-6 shadow-xl dark:bg-slate-900\">
        <div class=\"mb-4 flex flex-wrap items-start justify-between gap-4\">
          <div class=\"flex items-start gap-4\">
            <img src=\"{{ user_avatar(member) }}\" alt=\"avatar\" class=\"h-16 w-16 rounded-2xl object-cover\">
            <div>
              <h3 class=\"text-lg font-bold\">{{ member.full_name or member.username }}</h3>
              <div class=\"text-sm text-slate-500 dark:text-slate-400\">@{{ member.username }} • {{ member.department or 'Chưa cập nhật bộ phận' }}</div>
              <div class=\"text-sm text-slate-500 dark:text-slate-400\">{{ member.tasks|length }} công việc</div>
            </div>
          </div>
          <a href=\"{{ url_for('member_profile', user_id=member.id) }}\" class=\"rounded-2xl bg-blue-50 px-4 py-2 text-blue-700 dark:bg-blue-500/20 dark:text-blue-300\">Xem profile</a>
        </div>
        <form method=\"post\" class=\"grid grid-cols-1 gap-3 md:grid-cols-3\">
          <input type=\"hidden\" name=\"action\" value=\"update\">
          <input type=\"hidden\" name=\"user_id\" value=\"{{ member.id }}\">
          <input name=\"full_name\" value=\"{{ member.full_name or '' }}\" placeholder=\"Tên thành viên\" class=\"rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\">
          <input name=\"department\" value=\"{{ member.department or '' }}\" placeholder=\"Bộ phận\" class=\"rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\">
          <button class=\"rounded-2xl bg-slate-100 px-4 py-3 font-semibold dark:bg-slate-800\">Lưu thông tin</button>
        </form>
        <div class=\"mt-4 flex flex-wrap gap-2\">
          <form method=\"post\" onsubmit=\"return confirm('Reset mật khẩu về 123456 cho thành viên này?')\"><input type=\"hidden\" name=\"action\" value=\"reset_password\"><input type=\"hidden\" name=\"user_id\" value=\"{{ member.id }}\"><button class=\"rounded-2xl bg-amber-50 px-4 py-2 text-amber-700 dark:bg-amber-500/20 dark:text-amber-300\">Reset mật khẩu</button></form>
          <form method=\"post\" onsubmit=\"return confirm('Xóa thành viên này? Dữ liệu công việc cũng sẽ bị xóa.')\"><input type=\"hidden\" name=\"action\" value=\"delete\"><input type=\"hidden\" name=\"user_id\" value=\"{{ member.id }}\"><button class=\"rounded-2xl bg-red-50 px-4 py-2 text-red-700 dark:bg-red-500/20 dark:text-red-300\">Xóa thành viên</button></form>
        </div>
      </div>
      {% else %}
      <div class=\"rounded-[28px] bg-white p-10 text-center text-slate-500 shadow-xl dark:bg-slate-900 dark:text-slate-400\">Chưa có thành viên nào.</div>
      {% endfor %}
    </div>
  </div>
</div>
""",
)


PROFILE_HTML = BASE_HTML.replace(
    "__CONTENT__",
    """
<div class=\"mx-auto max-w-5xl p-4 sm:p-6\">
  <div class=\"grid grid-cols-1 gap-6 lg:grid-cols-3\">
    <div class=\"rounded-[28px] bg-white p-6 shadow-xl dark:bg-slate-900\">
      <div class=\"flex flex-col items-center text-center\">
        <img src=\"{{ user_avatar(member) }}\" alt=\"avatar\" class=\"h-32 w-32 rounded-3xl object-cover shadow-lg\">
        <h2 class=\"mt-4 text-2xl font-bold\">{{ member.full_name or member.username }}</h2>
        <div class=\"text-sm text-slate-500 dark:text-slate-400\">@{{ member.username }}</div>
        <div class=\"mt-2 rounded-full bg-slate-100 px-4 py-2 text-sm dark:bg-slate-800\">{{ member.department or 'Chưa cập nhật bộ phận' }}</div>
      </div>
    </div>
    <div class=\"space-y-6 lg:col-span-2\">
      <div class=\"rounded-[28px] bg-white p-6 shadow-xl dark:bg-slate-900\">
        <h3 class=\"mb-4 text-xl font-bold\">Thông tin cá nhân</h3>
        <div class=\"grid grid-cols-1 gap-4 md:grid-cols-2\">
          <div><div class=\"text-sm text-slate-500 dark:text-slate-400\">Tên thành viên</div><div class=\"mt-1 font-semibold\">{{ member.full_name or member.username }}</div></div>
          <div><div class=\"text-sm text-slate-500 dark:text-slate-400\">Bộ phận</div><div class=\"mt-1 font-semibold\">{{ member.department or 'Chưa cập nhật' }}</div></div>
          <div><div class=\"text-sm text-slate-500 dark:text-slate-400\">Email</div><div class=\"mt-1 font-semibold\">{{ member.email or 'Chưa cập nhật' }}</div></div>
          <div><div class=\"text-sm text-slate-500 dark:text-slate-400\">Ngày tạo tài khoản</div><div class=\"mt-1 font-semibold\">{{ member.created_at.strftime('%d/%m/%Y %H:%M') if member.created_at else '' }}</div></div>
          <div class=\"md:col-span-2\"><div class=\"text-sm text-slate-500 dark:text-slate-400\">Giới thiệu</div><div class=\"mt-1 whitespace-pre-line rounded-2xl bg-slate-50 p-4 text-sm dark:bg-slate-800\">{{ member.bio or 'Chưa cập nhật giới thiệu.' }}</div></div>
        </div>
      </div>
      <div class=\"rounded-[28px] bg-white p-6 shadow-xl dark:bg-slate-900\">
        <h3 class=\"mb-4 text-xl font-bold\">Tổng quan công việc</h3>
        <div class=\"grid grid-cols-1 gap-4 md:grid-cols-3\">
          <div class=\"rounded-2xl bg-slate-50 p-4 dark:bg-slate-800\"><div class=\"text-sm text-slate-500\">Báo cáo công việc</div><div class=\"mt-2 text-2xl font-bold\">{{ report_count }}</div></div>
          <div class=\"rounded-2xl bg-slate-50 p-4 dark:bg-slate-800\"><div class=\"text-sm text-slate-500\">Công việc tiếp theo</div><div class=\"mt-2 text-2xl font-bold\">{{ next_count }}</div></div>
          <div class=\"rounded-2xl bg-slate-50 p-4 dark:bg-slate-800\"><div class=\"text-sm text-slate-500\">Bình luận đã nhận</div><div class=\"mt-2 text-2xl font-bold\">{{ comment_count }}</div></div>
        </div>
      </div>
    </div>
  </div>
</div>
""",
)


ACCOUNT_HTML = BASE_HTML.replace(
    "__CONTENT__",
    """
<div class=\"mx-auto max-w-4xl p-4 sm:p-6\">
  <div class=\"rounded-[28px] bg-white p-6 shadow-xl dark:bg-slate-900\">
    <h2 class=\"mb-6 text-2xl font-bold\">Tài khoản</h2>
    <form method=\"post\" enctype=\"multipart/form-data\" class=\"grid grid-cols-1 gap-4 md:grid-cols-2\">
      <div class=\"md:col-span-2 flex items-center gap-4\">
        <img src=\"{{ user_avatar(user) }}\" alt=\"avatar\" class=\"h-24 w-24 rounded-3xl object-cover\">
        <div class=\"flex-1\">
          <label class=\"mb-1 block text-sm\">Ảnh đại diện</label>
          <input name=\"avatar\" type=\"file\" accept=\"image/png,image/jpeg,image/webp\" class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 text-sm dark:border-slate-700 dark:bg-slate-800\">
          <div class=\"mt-1 text-xs text-slate-500 dark:text-slate-400\">PNG/JPG/WEBP, tối đa 2MB.</div>
        </div>
      </div>
      <div><label class=\"mb-1 block text-sm\">Tên đăng nhập</label><input value=\"{{ user.username }}\" disabled class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 opacity-70 dark:border-slate-700 dark:bg-slate-800\"></div>
      <div><label class=\"mb-1 block text-sm\">Vai trò</label><input value=\"{{ 'Quản trị viên' if user.role == 'admin' else 'Thành viên' }}\" disabled class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 opacity-70 dark:border-slate-700 dark:bg-slate-800\"></div>
      <div><label class=\"mb-1 block text-sm\">Họ tên</label><input name=\"full_name\" value=\"{{ user.full_name or '' }}\" class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\"></div>
      <div><label class=\"mb-1 block text-sm\">Bộ phận</label><input name=\"department\" value=\"{{ user.department or '' }}\" class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\"></div>
      <div class=\"md:col-span-2\"><label class=\"mb-1 block text-sm\">Email</label><input name=\"email\" type=\"email\" value=\"{{ user.email or '' }}\" class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\"></div>
      <div class=\"md:col-span-2\"><label class=\"mb-1 block text-sm\">Giới thiệu bản thân</label><textarea name=\"bio\" rows=\"5\" class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\">{{ user.bio or '' }}</textarea></div>
      <div><label class=\"mb-1 block text-sm\">Mật khẩu mới</label><input name=\"new_password\" type=\"password\" class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\"></div>
      <div><label class=\"mb-1 block text-sm\">Xác nhận mật khẩu mới</label><input name=\"confirm_password\" type=\"password\" class=\"w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800\"></div>
      <div class=\"md:col-span-2\"><button class=\"rounded-2xl bg-blue-600 px-6 py-3 font-semibold text-white hover:bg-blue-700\">Lưu cập nhật</button></div>
    </form>
  </div>
</div>
""",
)

FEED_HTML = BASE_HTML.replace(
    "__CONTENT__",
    """
<div class="mx-auto max-w-6xl p-4 sm:p-6">
  <div class="grid grid-cols-1 gap-6 xl:grid-cols-3">
    <div class="xl:col-span-1">
      <div class="rounded-[28px] bg-white p-6 shadow-xl dark:bg-slate-900">
        <h2 class="mb-4 text-xl font-bold">Tạo bài đăng</h2>
        <form method="post" enctype="multipart/form-data" class="space-y-4">
          <div>
            <label class="mb-1 block text-sm">Loại bài đăng</label>
            <select name="post_kind" class="w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800">
              <option value="status">Cập nhật trạng thái</option>
              <option value="image">Đăng ảnh</option>
            </select>
          </div>
          <div>
            <label class="mb-1 block text-sm">Nội dung</label>
            <textarea name="content" rows="5" placeholder="Bạn đang muốn cập nhật điều gì?" class="w-full rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800"></textarea>
          </div>
          <div>
            <label class="mb-1 block text-sm">Ảnh bài đăng</label>
            <input name="image" type="file" accept="image/png,image/jpeg,image/webp" class="w-full rounded-2xl border border-slate-300 px-4 py-3 text-sm dark:border-slate-700 dark:bg-slate-800">
          </div>
          <button class="w-full rounded-2xl bg-blue-600 py-3 font-semibold text-white hover:bg-blue-700">Đăng bài</button>
        </form>
      </div>
    </div>
    <div class="space-y-4 xl:col-span-2">
      {% for post in posts %}
      <div id="post-{{ post.id }}" class="rounded-[28px] bg-white p-6 shadow-xl dark:bg-slate-900">
        <div class="flex items-start justify-between gap-4">
          <div class="flex items-start gap-4">
            <img src="{{ user_avatar(post.author) }}" alt="avatar" class="h-14 w-14 rounded-2xl object-cover">
            <div>
              <div class="font-semibold">{{ post.author.full_name or post.author.username }} {% if post.author.role == 'admin' %}<span class="ml-2 rounded-full bg-blue-100 px-2 py-1 text-xs text-blue-700 dark:bg-blue-500/20 dark:text-blue-300">Admin</span>{% endif %}</div>
              <div class="text-xs text-slate-500 dark:text-slate-400">{{ post.created_at.strftime('%d/%m/%Y %H:%M') }}</div>
            </div>
          </div>
          <span class="rounded-full px-3 py-1 text-xs font-semibold {{ feed_kind_badge(post) }}">{{ feed_kind_label(post) }}</span>
        </div>
        {% if post.content %}<div class="mt-4 whitespace-pre-line text-sm">{{ post.content }}</div>{% endif %}
        {% if post.image_data %}<img src="{{ post.image_data }}" alt="Ảnh bài đăng" class="mt-4 max-h-[420px] w-full rounded-3xl object-cover">{% endif %}
        <div class="mt-4 flex flex-wrap items-center gap-2 text-sm text-slate-500 dark:text-slate-400">
          <span>👍 {{ post.likes|length }} lượt thích</span>
          <span>💬 {{ post.feed_comments|length }} bình luận</span>
        </div>
        <div class="mt-4 flex flex-wrap gap-2">
          <form method="post" action="{{ url_for('toggle_feed_like', post_id=post.id) }}">
            <button class="rounded-2xl px-4 py-2 text-sm font-semibold {{ 'bg-rose-100 text-rose-700 dark:bg-rose-500/20 dark:text-rose-300' if post_liked(post, session_user) else 'bg-slate-100 dark:bg-slate-800' }}">{{ 'Bỏ thích' if post_liked(post, session_user) else 'Thích' }}</button>
          </form>
        </div>
        <div class="mt-4 space-y-3">
          {% for c in post.feed_comments|sort(attribute='created_at') %}
          <div class="rounded-2xl bg-slate-50 p-4 dark:bg-slate-800">
            <div class="flex items-center gap-3">
              <img src="{{ user_avatar(c.author) }}" alt="avatar" class="h-9 w-9 rounded-xl object-cover">
              <div>
                <div class="text-sm font-semibold">{{ c.author.full_name or c.author.username }}</div>
                <div class="text-xs text-slate-500 dark:text-slate-400">{{ c.created_at.strftime('%d/%m/%Y %H:%M') }}</div>
              </div>
            </div>
            <div class="mt-2 whitespace-pre-line text-sm">{{ c.content }}</div>
          </div>
          {% endfor %}
        </div>
        <form method="post" action="{{ url_for('add_feed_comment', post_id=post.id) }}" class="mt-4 flex flex-col gap-3 sm:flex-row">
          <input name="content" required placeholder="Viết bình luận..." class="flex-1 rounded-2xl border border-slate-300 px-4 py-3 dark:border-slate-700 dark:bg-slate-800">
          <button class="rounded-2xl bg-blue-600 px-5 py-3 text-sm font-semibold text-white hover:bg-blue-700">Bình luận</button>
        </form>
      </div>
      {% else %}
      <div class="rounded-[28px] bg-white p-10 text-center text-slate-500 shadow-xl dark:bg-slate-900 dark:text-slate-400">Chưa có bài đăng nào.</div>
      {% endfor %}
    </div>
  </div>
</div>
""",
)

PERSONAL_PROFILE_HTML = BASE_HTML.replace(
    "__CONTENT__",
    """
<div class="mx-auto max-w-6xl p-4 sm:p-6">
  <div class="grid grid-cols-1 gap-6 lg:grid-cols-3">
    <div class="rounded-[28px] bg-white p-6 shadow-xl dark:bg-slate-900">
      <div class="flex flex-col items-center text-center">
        <img src="{{ user_avatar(user) }}" alt="avatar" class="h-32 w-32 rounded-3xl object-cover shadow-lg">
        <h2 class="mt-4 text-2xl font-bold">{{ user.full_name or user.username }}</h2>
        <div class="text-sm text-slate-500 dark:text-slate-400">@{{ user.username }}</div>
        <div class="mt-2 rounded-full bg-slate-100 px-4 py-2 text-sm dark:bg-slate-800">{{ user.department or 'Chưa cập nhật bộ phận' }}</div>
        <a href="{{ url_for('account') }}" class="mt-4 rounded-2xl bg-blue-600 px-5 py-3 text-sm font-semibold text-white hover:bg-blue-700">Chỉnh sửa hồ sơ</a>
      </div>
    </div>
    <div class="space-y-6 lg:col-span-2">
      <div class="rounded-[28px] bg-white p-6 shadow-xl dark:bg-slate-900">
        <h3 class="mb-4 text-xl font-bold">Thông tin cá nhân</h3>
        <div class="grid grid-cols-1 gap-4 md:grid-cols-2">
          <div><div class="text-sm text-slate-500 dark:text-slate-400">Họ tên</div><div class="mt-1 font-semibold">{{ user.full_name or user.username }}</div></div>
          <div><div class="text-sm text-slate-500 dark:text-slate-400">Bộ phận</div><div class="mt-1 font-semibold">{{ user.department or 'Chưa cập nhật' }}</div></div>
          <div><div class="text-sm text-slate-500 dark:text-slate-400">Email</div><div class="mt-1 font-semibold">{{ user.email or 'Chưa cập nhật' }}</div></div>
          <div><div class="text-sm text-slate-500 dark:text-slate-400">Vai trò</div><div class="mt-1 font-semibold">{{ 'Quản trị viên' if user.role == 'admin' else 'Thành viên' }}</div></div>
          <div class="md:col-span-2"><div class="text-sm text-slate-500 dark:text-slate-400">Giới thiệu</div><div class="mt-1 whitespace-pre-line rounded-2xl bg-slate-50 p-4 text-sm dark:bg-slate-800">{{ user.bio or 'Chưa cập nhật giới thiệu.' }}</div></div>
        </div>
      </div>
      <div class="rounded-[28px] bg-white p-6 shadow-xl dark:bg-slate-900">
        <h3 class="mb-4 text-xl font-bold">Tổng quan</h3>
        <div class="grid grid-cols-1 gap-4 md:grid-cols-4">
          <div class="rounded-2xl bg-slate-50 p-4 dark:bg-slate-800"><div class="text-sm text-slate-500">Bài đăng</div><div class="mt-2 text-2xl font-bold">{{ post_count }}</div></div>
          <div class="rounded-2xl bg-slate-50 p-4 dark:bg-slate-800"><div class="text-sm text-slate-500">Lượt thích nhận được</div><div class="mt-2 text-2xl font-bold">{{ like_count }}</div></div>
          <div class="rounded-2xl bg-slate-50 p-4 dark:bg-slate-800"><div class="text-sm text-slate-500">Bình luận nhận được</div><div class="mt-2 text-2xl font-bold">{{ received_comment_count }}</div></div>
          <div class="rounded-2xl bg-slate-50 p-4 dark:bg-slate-800"><div class="text-sm text-slate-500">Công việc</div><div class="mt-2 text-2xl font-bold">{{ task_count }}</div></div>
        </div>
      </div>
      <div class="rounded-[28px] bg-white p-6 shadow-xl dark:bg-slate-900">
        <div class="mb-4 flex items-center justify-between gap-3">
          <h3 class="text-xl font-bold">Bài đăng gần đây</h3>
          <a href="{{ url_for('newfeed') }}" class="rounded-2xl bg-slate-100 px-4 py-2 text-sm dark:bg-slate-800">Mở Newfeed</a>
        </div>
        <div class="space-y-4">
          {% for post in posts %}
          <div class="rounded-2xl bg-slate-50 p-4 dark:bg-slate-800">
            <div class="flex items-center justify-between gap-3"><div class="font-semibold">{{ feed_kind_label(post) }}</div><div class="text-xs text-slate-500 dark:text-slate-400">{{ post.created_at.strftime('%d/%m/%Y %H:%M') }}</div></div>
            {% if post.content %}<div class="mt-2 whitespace-pre-line text-sm">{{ post.content }}</div>{% endif %}
            {% if post.image_data %}<img src="{{ post.image_data }}" alt="Ảnh" class="mt-3 max-h-64 w-full rounded-2xl object-cover">{% endif %}
          </div>
          {% else %}
          <div class="rounded-2xl bg-slate-50 p-6 text-center text-sm text-slate-500 dark:bg-slate-800 dark:text-slate-400">Chưa có bài đăng nào.</div>
          {% endfor %}
        </div>
      </div>
    </div>
  </div>
</div>
""",
)



# ---------- routes ----------
@app.route("/assets/logo-vets")
def asset_logo():
    if os.path.exists(LOGO_PATH):
        return send_file(LOGO_PATH, mimetype="image/png")
    return "", 404


@app.route("/", methods=["GET", "POST"])
def login():
    if session.get("user_id"):
        return redirect(url_for("dashboard" if session.get("role") == "admin" else "report_tasks"))
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        user = User.query.filter_by(username=username).first()
        if user and user.is_active and check_password_hash(user.password, password):
            session["user_id"] = user.id
            session["role"] = user.role
            flash("Đăng nhập thành công.", "success")
            return redirect(url_for("dashboard" if user.role == "admin" else "report_tasks"))
        flash("Sai tên đăng nhập hoặc mật khẩu.", "error")
    return render_template_string(LOGIN_HTML, page_title="Đăng nhập", active_page="")


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.route("/reports", methods=["GET", "POST"])
@member_required
def report_tasks():
    user = current_user()
    if request.method == "POST":
        title = request.form.get("title", "").strip()
        description = request.form.get("description", "").strip()
        report_date = parse_date(request.form.get("report_date"))
        deadline = parse_date(request.form.get("deadline"))
        try:
            progress = int(request.form.get("progress", 0) or 0)
        except Exception:
            progress = 0
        if not title or not report_date or not deadline:
            flash("Vui lòng nhập đầy đủ ngày báo cáo, tên công việc và deadline.", "error")
            return redirect(url_for("report_tasks"))
        task = Task(
            user_id=user.id,
            category="report",
            title=title,
            description=description,
            progress=max(0, min(progress, 100)),
            deadline=deadline,
            report_date=report_date,
        )
        db.session.add(task)
        db.session.commit()
        flash("Đã lưu báo cáo công việc.", "success")
        return redirect(url_for("report_tasks"))
    tasks = Task.query.filter_by(user_id=user.id, category="report").order_by(Task.report_date.desc(), Task.created_at.desc()).all()
    return render_template_string(
        TASK_LIST_TEMPLATE,
        page_title="Báo cáo công việc",
        active_page="report",
        header_title="Báo cáo công việc",
        header_subtitle="",
        form_title="Tạo báo cáo công việc",
        submit_label="Lưu báo cáo",
        list_title="Danh sách báo cáo công việc",
        category="report",
        tasks=tasks,
        status_of_task=status_of_task,
        task_badge_class=task_badge_class,
        task_time_label=task_time_label,
    )


@app.route("/next-tasks", methods=["GET", "POST"])
@member_required
def next_tasks():
    user = current_user()
    if request.method == "POST":
        title = request.form.get("title", "").strip()
        description = request.form.get("description", "").strip()
        start_date = parse_date(request.form.get("start_date"))
        end_date = parse_date(request.form.get("end_date"))
        try:
            progress = int(request.form.get("progress", 0) or 0)
        except Exception:
            progress = 0
        if not title or not start_date or not end_date:
            flash("Vui lòng nhập đầy đủ tên công việc, ngày bắt đầu và ngày kết thúc triển khai.", "error")
            return redirect(url_for("next_tasks"))
        if end_date < start_date:
            flash("Ngày kết thúc triển khai phải lớn hơn hoặc bằng ngày bắt đầu.", "error")
            return redirect(url_for("next_tasks"))
        task = Task(
            user_id=user.id,
            category="next",
            title=title,
            description=description,
            progress=max(0, min(progress, 100)),
            deadline=end_date,
            report_date=date.today(),
            start_date=start_date,
            end_date=end_date,
        )
        db.session.add(task)
        db.session.commit()
        flash("Đã lưu công việc tiếp theo.", "success")
        return redirect(url_for("next_tasks"))
    tasks = Task.query.filter_by(user_id=user.id, category="next").order_by(Task.start_date.asc(), Task.end_date.asc(), Task.created_at.desc()).all()
    return render_template_string(
        TASK_LIST_TEMPLATE,
        page_title="Công việc tiếp theo",
        active_page="next",
        header_title="Công việc tiếp theo",
        header_subtitle="",
        form_title="Tạo công việc tiếp theo",
        submit_label="Lưu công việc",
        list_title="Danh sách công việc tiếp theo",
        category="next",
        tasks=tasks,
        status_of_task=status_of_task,
        task_badge_class=task_badge_class,
        task_time_label=task_time_label,
    )


@app.route("/task/<int:task_id>/edit", methods=["GET", "POST"])
@member_required
def edit_task(task_id: int):
    task = db.session.get(Task, task_id)
    user = current_user()
    if not task or task.user_id != user.id:
        flash("Bạn không có quyền sửa công việc này.", "error")
        return redirect(url_for("report_tasks"))
    if request.method == "POST":
        task.title = request.form.get("title", "").strip()
        task.description = request.form.get("description", "").strip()
        try:
            task.progress = max(0, min(int(request.form.get("progress", 0) or 0), 100))
        except Exception:
            task.progress = 0
        if task.category == "report":
            report_date = parse_date(request.form.get("report_date"))
            deadline = parse_date(request.form.get("deadline"))
            if not task.title or not report_date or not deadline:
                flash("Vui lòng nhập đầy đủ thông tin.", "error")
                return redirect(url_for("edit_task", task_id=task.id))
            task.report_date = report_date
            task.deadline = deadline
        else:
            start_date = parse_date(request.form.get("start_date"))
            end_date = parse_date(request.form.get("end_date"))
            if not task.title or not start_date or not end_date or end_date < start_date:
                flash("Vui lòng nhập đúng ngày bắt đầu và ngày kết thúc triển khai.", "error")
                return redirect(url_for("edit_task", task_id=task.id))
            task.start_date = start_date
            task.end_date = end_date
            task.deadline = end_date
        db.session.commit()
        flash("Đã cập nhật công việc.", "success")
        return redirect(url_for("report_tasks" if task.category == "report" else "next_tasks"))
    return render_template_string(
        EDIT_TASK_HTML,
        page_title="Sửa công việc",
        active_page="report" if task.category == "report" else "next",
        header_title="Cập nhật công việc",
        header_subtitle="",
        task=task,
    )


@app.route("/task/<int:task_id>/delete", methods=["POST"])
@member_required
def delete_task(task_id: int):
    task = db.session.get(Task, task_id)
    user = current_user()
    if not task or task.user_id != user.id:
        flash("Bạn không có quyền xóa công việc này.", "error")
        return redirect(url_for("report_tasks"))
    Notification.query.filter_by(ref_task_id=task.id).delete()
    TaskComment.query.filter_by(task_id=task.id).delete()
    db.session.delete(task)
    db.session.commit()
    flash("Đã xóa công việc.", "success")
    return redirect(url_for("report_tasks" if task.category == "report" else "next_tasks"))


@app.route("/task/<int:task_id>")
@login_required
def task_detail(task_id: int):
    task = db.session.get(Task, task_id)
    user = current_user()
    if not task or task.category != "report" or not can_view_task(user, task):
        flash("Bạn không có quyền xem công việc này.", "error")
        return redirect(url_for("dashboard" if session.get("role") == "admin" else "report_tasks"))
    comments = TaskComment.query.filter_by(task_id=task.id).order_by(TaskComment.created_at.asc()).all()
    return render_template_string(
        TASK_DETAIL_HTML,
        page_title="Bình luận công việc",
        active_page="dashboard" if user.role == "admin" else "report",
        header_title="Trao đổi công việc",
        header_subtitle="",
        task=task,
        comments=comments,
        status_of_task=status_of_task,
        task_badge_class=task_badge_class,
        task_time_label=task_time_label,
    )


@app.route("/task/<int:task_id>/comment", methods=["POST"])
@login_required
def add_comment(task_id: int):
    task = db.session.get(Task, task_id)
    user = current_user()
    content = request.form.get("content", "").strip()
    if not task or task.category != "report" or not content:
        flash("Không thể gửi bình luận.", "error")
        return redirect(url_for("dashboard" if session.get("role") == "admin" else "report_tasks"))
    if user.role == "member" and task.user_id != user.id:
        flash("Bạn không có quyền bình luận công việc này.", "error")
        return redirect(url_for("report_tasks"))
    db.session.add(TaskComment(task_id=task.id, user_id=user.id, content=content))
    if user.role == "admin":
        create_notification(task.user_id, "Bình luận mới", f"Admin vừa bình luận công việc '{task.title}'.", url_for("task_detail", task_id=task.id), kind="comment", ref_task_id=task.id)
    else:
        for admin in User.query.filter_by(role="admin").all():
            create_notification(admin.id, "Phản hồi mới", f"{user.full_name or user.username} vừa phản hồi công việc '{task.title}'.", url_for("task_detail", task_id=task.id), kind="reply", ref_task_id=task.id)
    db.session.commit()
    flash("Đã gửi bình luận.", "success")
    return redirect(url_for("task_detail", task_id=task.id))


@app.route("/dashboard")
@admin_required
def dashboard():
    member_id = request.args.get("member_id", type=int)
    department = request.args.get("department", "").strip()
    day_value = parse_date(request.args.get("day"))
    month_value = request.args.get("month", "").strip()
    year_value = request.args.get("year", type=int)

    report_rows = filter_reports(member_id, department, day_value, month_value, year_value).all()
    next_rows = filter_next_tasks(member_id, department, day_value, month_value, year_value).all()
    total_reports = len(report_rows)
    total_next = len(next_rows)
    overdue_reports = sum(1 for t in report_rows if t.deadline and t.deadline < date.today() and t.progress < 100)
    completed_on_time = sum(1 for t in report_rows if t.progress >= 100 and t.deadline and t.deadline >= date.today())

    kpi = {}
    for task in report_rows:
        owner = task.owner
        if not owner:
            continue
        row = kpi.setdefault(owner.id, {"name": owner.full_name or owner.username, "progress": [], "on_time": []})
        row["progress"].append(task.progress)
        row["on_time"].append(1 if task.progress >= 100 and task.deadline and task.deadline >= date.today() else 0)

    leaderboard = []
    for uid, row in kpi.items():
        avg_progress = sum(row["progress"]) / len(row["progress"]) if row["progress"] else 0
        on_time_rate = (sum(row["on_time"]) / len(row["on_time"]) * 100) if row["on_time"] else 0
        leaderboard.append({"user_id": uid, "name": row["name"], "avg_progress": round(avg_progress, 1), "on_time_rate": round(on_time_rate, 1), "score": round(on_time_rate * 0.6 + avg_progress * 0.4, 1)})
    leaderboard.sort(key=lambda x: x["score"], reverse=True)

    members = User.query.filter_by(role="member").order_by(User.full_name.asc(), User.username.asc()).all()
    departments = [row[0] for row in db.session.query(User.department).filter(User.role == "member", User.department != "").distinct().order_by(User.department.asc()).all()]
    labels = [row["name"] for row in leaderboard]
    scores = [row["score"] for row in leaderboard]

    export_params = {}
    if member_id:
        export_params["member_id"] = member_id
    if department:
        export_params["department"] = department
    if day_value:
        export_params["day"] = day_value.strftime("%Y-%m-%d")
    if month_value:
        export_params["month"] = month_value
    if year_value:
        export_params["year"] = year_value

    return render_template_string(
        DASHBOARD_HTML,
        page_title="Dashboard",
        active_page="dashboard",
        header_title="Dashboard quản trị",
        header_subtitle="",
        total_reports=total_reports,
        total_next=total_next,
        overdue_reports=overdue_reports,
        ontime_percent=round((completed_on_time / total_reports) * 100, 1) if total_reports else 0,
        leaderboard=leaderboard,
        recent_reports=report_rows[:100],
        next_tasks=next_rows[:100],
        members=members,
        departments=departments,
        filters={"member_id": member_id, "department": department, "day": day_value.strftime("%Y-%m-%d") if day_value else "", "month": month_value, "year": year_value or ""},
        export_url=url_for("export_reports", **export_params),
        labels=json.dumps(labels, ensure_ascii=False),
        scores=json.dumps(scores),
        status_of_task=status_of_task,
        task_badge_class=task_badge_class,
    )


@app.route("/dashboard/export")
@admin_required
def export_reports():
    member_id = request.args.get("member_id", type=int)
    department = request.args.get("department", "").strip()
    day_value = parse_date(request.args.get("day"))
    month_value = request.args.get("month", "").strip()
    year_value = request.args.get("year", type=int)
    reports = filter_reports(member_id, department, day_value, month_value, year_value).all()

    wb = Workbook()
    ws = wb.active
    ws.title = "Bao cao cong viec"
    headers = ["Thành viên", "Tên đăng nhập", "Bộ phận", "Ngày báo cáo", "Tên công việc", "Mô tả", "Tiến độ (%)", "Deadline", "Trạng thái", "Số bình luận", "Cập nhật lần cuối"]
    fill = PatternFill("solid", fgColor="1D4ED8")
    font = Font(color="FFFFFF", bold=True)
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    for row_idx, task in enumerate(reports, start=2):
        ws.cell(row=row_idx, column=1, value=task.owner.full_name or task.owner.username)
        ws.cell(row=row_idx, column=2, value=task.owner.username)
        ws.cell(row=row_idx, column=3, value=task.owner.department or "")
        ws.cell(row=row_idx, column=4, value=task.report_date.strftime("%d/%m/%Y") if task.report_date else "")
        ws.cell(row=row_idx, column=5, value=task.title)
        ws.cell(row=row_idx, column=6, value=task.description or "")
        ws.cell(row=row_idx, column=7, value=task.progress)
        ws.cell(row=row_idx, column=8, value=task.deadline.strftime("%d/%m/%Y") if task.deadline else "")
        ws.cell(row=row_idx, column=9, value=status_of_task(task))
        ws.cell(row=row_idx, column=10, value=len(task.comments))
        ws.cell(row=row_idx, column=11, value=task.updated_at.strftime("%d/%m/%Y %H:%M") if task.updated_at else "")
    widths = {1: 24, 2: 18, 3: 20, 4: 14, 5: 34, 6: 42, 7: 12, 8: 14, 9: 18, 10: 12, 11: 20}
    for idx, width in widths.items():
        ws.column_dimensions[chr(64 + idx)].width = width
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    filename = f"bao_cao_cong_viec_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    return send_file(output, as_attachment=True, download_name=filename, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/members", methods=["GET", "POST"])
@admin_required
def member_management():
    if request.method == "POST":
        action = request.form.get("action")
        if action == "create":
            username = request.form.get("username", "").strip()
            full_name = request.form.get("full_name", "").strip()
            password = request.form.get("password", "").strip()
            department = request.form.get("department", "").strip()
            if not username or not full_name or not password:
                flash("Vui lòng nhập tên đăng nhập, tên thành viên và mật khẩu.", "error")
                return redirect(url_for("member_management"))
            if User.query.filter_by(username=username).first():
                flash("Tên đăng nhập đã tồn tại.", "error")
                return redirect(url_for("member_management"))
            member = User(username=username, full_name=full_name, password=generate_password_hash(password), role="member", department=department, is_active=True)
            db.session.add(member)
            db.session.commit()
            flash("Đã tạo tài khoản thành viên.", "success")
            return redirect(url_for("member_management"))

        user_id = request.form.get("user_id", type=int)
        member = db.session.get(User, user_id)
        if not member or member.role != "member":
            flash("Không tìm thấy thành viên.", "error")
            return redirect(url_for("member_management"))

        if action == "update":
            member.full_name = request.form.get("full_name", "").strip()
            member.department = request.form.get("department", "").strip()
            db.session.commit()
            flash("Đã cập nhật thông tin thành viên.", "success")
            return redirect(url_for("member_management"))
        if action == "reset_password":
            member.password = generate_password_hash("123456")
            db.session.commit()
            flash("Đã reset mật khẩu về 123456.", "success")
            return redirect(url_for("member_management"))
        if action == "delete":
            task_ids = [t.id for t in Task.query.filter_by(user_id=member.id).all()]
            if task_ids:
                TaskComment.query.filter(TaskComment.task_id.in_(task_ids)).delete(synchronize_session=False)
                Notification.query.filter(Notification.ref_task_id.in_(task_ids)).delete(synchronize_session=False)
            Notification.query.filter_by(user_id=member.id).delete()
            Task.query.filter_by(user_id=member.id).delete()
            db.session.delete(member)
            db.session.commit()
            flash("Đã xóa thành viên và dữ liệu liên quan.", "success")
            return redirect(url_for("member_management"))

    members = User.query.filter_by(role="member").order_by(User.created_at.desc()).all()
    return render_template_string(
        MEMBERS_HTML,
        page_title="Quản lý thành viên",
        active_page="members",
        header_title="Quản lý thành viên",
        header_subtitle="",
        members=members,
    )


@app.route("/members/<int:user_id>")
@admin_required
def member_profile(user_id: int):
    member = db.session.get(User, user_id)
    if not member or member.role != "member":
        flash("Không tìm thấy thành viên.", "error")
        return redirect(url_for("member_management"))
    report_count = Task.query.filter_by(user_id=member.id, category="report").count()
    next_count = Task.query.filter_by(user_id=member.id, category="next").count()
    comment_count = db.session.query(TaskComment).join(Task, Task.id == TaskComment.task_id).filter(Task.user_id == member.id).count()
    feed_count = FeedPost.query.filter_by(user_id=member.id).count()
    return render_template_string(
        PROFILE_HTML,
        page_title="Profile thành viên",
        active_page="members",
        header_title="Profile thành viên",
        header_subtitle="",
        member=member,
        report_count=report_count,
        next_count=next_count,
        comment_count=comment_count,
        feed_count=feed_count,
    )


@app.route("/account", methods=["GET", "POST"])
@login_required
def account():
    user = current_user()
    if request.method == "POST":
        user.full_name = request.form.get("full_name", "").strip()
        user.department = request.form.get("department", "").strip()
        user.email = request.form.get("email", "").strip()
        user.bio = request.form.get("bio", "").strip()
        old_avatar = user.avatar_data or ""
        avatar_data = file_to_data_uri(request.files.get("avatar"))
        avatar_changed = False
        if avatar_data:
            user.avatar_data = avatar_data
            avatar_changed = avatar_data != old_avatar
        new_password = request.form.get("new_password", "")
        confirm_password = request.form.get("confirm_password", "")
        if new_password or confirm_password:
            if new_password != confirm_password:
                flash("Xác nhận mật khẩu mới không khớp.", "error")
                return redirect(url_for("account"))
            user.password = generate_password_hash(new_password)
        db.session.commit()
        if avatar_changed and user.avatar_data:
            db.session.add(FeedPost(user_id=user.id, kind="avatar", content=f"{user.full_name or user.username} vừa cập nhật ảnh đại diện.", image_data=user.avatar_data))
            db.session.commit()
        flash("Đã cập nhật tài khoản.", "success")
        return redirect(url_for("account"))
    return render_template_string(
        ACCOUNT_HTML,
        page_title="Tài khoản",
        active_page="account",
        header_title="Tài khoản",
        header_subtitle="",
        user=user,
    )


@app.route("/newfeed", methods=["GET", "POST"])
@login_required
def newfeed():
    user = current_user()
    if request.method == "POST":
        content = request.form.get("content", "").strip()
        requested_kind = request.form.get("post_kind", "status").strip()
        image_data = file_to_data_uri(request.files.get("image"))
        kind = "image" if image_data else "status"
        if requested_kind == "image" and not image_data:
            flash("Bạn đã chọn đăng ảnh nhưng chưa tải ảnh lên.", "error")
            return redirect(url_for("newfeed"))
        if not content and not image_data:
            flash("Vui lòng nhập nội dung hoặc chọn ảnh để đăng bài.", "error")
            return redirect(url_for("newfeed"))
        post = FeedPost(user_id=user.id, kind=kind, content=content, image_data=image_data or "")
        db.session.add(post)
        db.session.commit()
        flash("Đã đăng bài lên Newfeed.", "success")
        return redirect(url_for("newfeed") + f"#post-{post.id}")
    posts = FeedPost.query.order_by(FeedPost.created_at.desc(), FeedPost.id.desc()).all()
    return render_template_string(
        FEED_HTML,
        page_title="Newfeed",
        active_page="newfeed",
        header_title="Newfeed",
        header_subtitle="",
        posts=posts,
        feed_kind_label=feed_kind_label,
        feed_kind_badge=feed_kind_badge,
        post_liked=post_liked,
    )


@app.route("/feed/<int:post_id>/like", methods=["POST"])
@login_required
def toggle_feed_like(post_id: int):
    user = current_user()
    post = db.session.get(FeedPost, post_id)
    if not post:
        flash("Không tìm thấy bài đăng.", "error")
        return redirect(url_for("newfeed"))
    like = FeedLike.query.filter_by(post_id=post.id, user_id=user.id).first()
    if like:
        db.session.delete(like)
    else:
        db.session.add(FeedLike(post_id=post.id, user_id=user.id))
        if post.user_id != user.id:
            create_notification(post.user_id, "Lượt thích mới", f"{user.full_name or user.username} vừa thích bài đăng của bạn.", url_for("newfeed") + f"#post-{post.id}", kind="feed_like")
    db.session.commit()
    return redirect(url_for("newfeed") + f"#post-{post.id}")


@app.route("/feed/<int:post_id>/comment", methods=["POST"])
@login_required
def add_feed_comment(post_id: int):
    user = current_user()
    post = db.session.get(FeedPost, post_id)
    content = request.form.get("content", "").strip()
    if not post or not content:
        flash("Không thể gửi bình luận.", "error")
        return redirect(url_for("newfeed"))
    db.session.add(FeedComment(post_id=post.id, user_id=user.id, content=content))
    if post.user_id != user.id:
        create_notification(post.user_id, "Bình luận bài đăng", f"{user.full_name or user.username} vừa bình luận bài đăng của bạn.", url_for("newfeed") + f"#post-{post.id}", kind="feed_comment")
    db.session.commit()
    return redirect(url_for("newfeed") + f"#post-{post.id}")


@app.route("/profile")
@login_required
def profile():
    user = current_user()
    posts = FeedPost.query.filter_by(user_id=user.id).order_by(FeedPost.created_at.desc(), FeedPost.id.desc()).limit(10).all()
    post_count = FeedPost.query.filter_by(user_id=user.id).count()
    like_count = db.session.query(FeedLike).join(FeedPost, FeedPost.id == FeedLike.post_id).filter(FeedPost.user_id == user.id).count()
    received_comment_count = db.session.query(FeedComment).join(FeedPost, FeedPost.id == FeedComment.post_id).filter(FeedPost.user_id == user.id).count()
    task_count = Task.query.filter_by(user_id=user.id).count()
    return render_template_string(
        PERSONAL_PROFILE_HTML,
        page_title="Trang cá nhân",
        active_page="profile",
        header_title="Trang cá nhân",
        header_subtitle="",
        user=user,
        posts=posts,
        post_count=post_count,
        like_count=like_count,
        received_comment_count=received_comment_count,
        task_count=task_count,
        feed_kind_label=feed_kind_label,
    )


@app.route("/notifications")
@login_required
def notifications():
    user = current_user()
    ensure_deadline_notifications(user)
    items = Notification.query.filter_by(user_id=user.id).order_by(Notification.created_at.desc(), Notification.id.desc()).limit(50).all()
    data = [
        {
            "id": item.id,
            "title": item.title,
            "message": item.message,
            "link": item.link,
            "is_read": bool(item.is_read),
            "created_at": item.created_at.strftime("%d/%m/%Y %H:%M") if item.created_at else "",
        }
        for item in items
    ]
    count = Notification.query.filter_by(user_id=user.id, is_read=False).count()
    return jsonify({"count": count, "items": data})


@app.route("/notifications/<int:noti_id>/read", methods=["POST"])
@login_required
def notification_read(noti_id: int):
    user = current_user()
    noti = db.session.get(Notification, noti_id)
    if not noti or noti.user_id != user.id:
        return jsonify({"ok": False, "count": Notification.query.filter_by(user_id=user.id, is_read=False).count()}), 404
    noti.is_read = True
    db.session.commit()
    return jsonify({"ok": True, "count": Notification.query.filter_by(user_id=user.id, is_read=False).count()})


if __name__ == "__main__":
    with app.app_context():
        db.create_all()
        ensure_sqlite_columns()
        db.create_all()
        ensure_admin()
    app.run(debug=True)
