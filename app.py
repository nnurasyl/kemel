import os
import re
import uuid
import hashlib
import secrets
from io import BytesIO
from pathlib import Path
from functools import wraps
from datetime import datetime, timedelta
from collections import defaultdict

from flask import (Flask, render_template, request, redirect,
                   url_for, session, flash, jsonify, send_file, abort, g)
from flask_sqlalchemy import SQLAlchemy
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename
from sqlalchemy.exc import IntegrityError
from sqlalchemy import or_

try:
    from docx import Document as DocxDocument
    from docx.shared import Pt
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False

try:
    import qrcode, io as _io, base64 as _b64
    QR_AVAILABLE = True
except ImportError:
    QR_AVAILABLE = False

import requests as http_requests

# ──────────────────────────────────────────────
# Config
# ──────────────────────────────────────────────
app = Flask(__name__)
app.secret_key = os.environ.get('SECRET_KEY', secrets.token_hex(32))
Path(app.instance_path).mkdir(parents=True, exist_ok=True)
default_db_path = '/tmp/kemel.db' if os.environ.get('VERCEL') else str(Path(app.instance_path).resolve() / 'kemel.db')
app.config['SQLALCHEMY_DATABASE_URI'] = os.environ.get(
    'DATABASE_URL', f'sqlite:///{default_db_path}')
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50 MB
app.config['PERMANENT_SESSION_LIFETIME'] = timedelta(hours=2)
app.config['SESSION_COOKIE_HTTPONLY'] = True
app.config['SESSION_COOKIE_SAMESITE'] = 'Lax'
db = SQLAlchemy(app)

# ──────────────────────────────────────────────
# Brute-force protection (in-memory)
# ──────────────────────────────────────────────
_login_attempts = defaultdict(list)   # ip -> [timestamps]
MAX_LOGIN_ATTEMPTS = 5
LOCKOUT_SECONDS = 300  # 5 min

AVATAR_FOLDER   = 'static/img/avatars'
UPLOADS_FOLDER  = 'static/uploads'
DEFAULT_AVATAR  = 'default_avatar.png'
OLLAMA_URL      = 'http://localhost:11434/api/generate'
OLLAMA_MODEL    = 'llama3.1'
GEMINI_API_KEY  = os.environ.get('GEMINI_API_KEY') or os.environ.get('GOOGLE_API_KEY', '')
GEMINI_MODEL    = os.environ.get('GEMINI_MODEL', 'gemini-1.5-flash')
ALLOWED_EXT     = {'pdf','doc','docx','xls','xlsx','ppt','pptx','txt','png','jpg','jpeg'}

for _d in ['static/img', AVATAR_FOLDER, UPLOADS_FOLDER]:
    os.makedirs(os.path.join(app.root_path, _d), exist_ok=True)


def allowed_file(fn):
    return '.' in fn and fn.rsplit('.', 1)[1].lower() in ALLOWED_EXT


# ──────────────────────────────────────────────
# Models
# ──────────────────────────────────────────────
class User(db.Model):
    id         = db.Column(db.Integer, primary_key=True)
    username   = db.Column(db.String(80), nullable=False)
    email      = db.Column(db.String(120), unique=True, nullable=False)
    password   = db.Column(db.String(120), nullable=False)
    avatar     = db.Column(db.String(120), default=DEFAULT_AVATAR)
    avatar_data = db.Column(db.LargeBinary, nullable=True)
    avatar_mime  = db.Column(db.String(120), default='')
    reputation = db.Column(db.Float, default=100.0)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)


class Company(db.Model):
    id          = db.Column(db.Integer, primary_key=True)
    name        = db.Column(db.String(200), nullable=False)
    industry    = db.Column(db.String(100), default='')
    description = db.Column(db.Text, default='')
    created_by  = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=False)
    created_at  = db.Column(db.DateTime, default=datetime.utcnow)
    creator     = db.relationship('User', backref='owned_companies')


class Membership(db.Model):
    id         = db.Column(db.Integer, primary_key=True)
    user_id    = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=False)
    company_id = db.Column(db.Integer, db.ForeignKey('company.id'), nullable=False)
    role       = db.Column(db.String(20), default='worker')    # admin / manager / worker
    status     = db.Column(db.String(20), default='pending')   # pending / approved / rejected
    joined_at  = db.Column(db.DateTime, default=datetime.utcnow)
    user       = db.relationship('User', backref='memberships')
    company    = db.relationship('Company', backref='memberships')


class Document(db.Model):
    id              = db.Column(db.Integer, primary_key=True)
    uid             = db.Column(db.String(36), unique=True, default=lambda: str(uuid.uuid4()))
    title           = db.Column(db.String(300), nullable=False)
    description     = db.Column(db.Text, default='')        # instructions for assignee
    content         = db.Column(db.Text, default='')         # AI-generated text (optional)
    doc_type        = db.Column(db.String(50), default='general')
    priority        = db.Column(db.String(20), default='task')  # task | informational
    # Statuses: draft → sent → completed → approved/archived  OR  → rejected (redo)
    status          = db.Column(db.String(30), default='draft')
    created_by      = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=False)
    company_id      = db.Column(db.Integer, db.ForeignKey('company.id'), nullable=True)
    assigned_to     = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=True)
    deadline        = db.Column(db.DateTime, nullable=True)
    is_archived     = db.Column(db.Boolean, default=False)
    # Sender's attachment
    file_path       = db.Column(db.String(300), default='')
    file_name       = db.Column(db.String(300), default='')
    file_data       = db.Column(db.LargeBinary, nullable=True)
    file_mime       = db.Column(db.String(120), default='')
    # Worker's completion
    completion_note = db.Column(db.Text, default='')
    response_file   = db.Column(db.String(300), default='')
    response_name   = db.Column(db.String(300), default='')
    response_data    = db.Column(db.LargeBinary, nullable=True)
    response_mime    = db.Column(db.String(120), default='')
    completed_at    = db.Column(db.DateTime, nullable=True)
    # AI audit
    ai_review_note  = db.Column(db.Text, default='')
    ai_score        = db.Column(db.Float, default=0)
    ai_flagged      = db.Column(db.Boolean, default=False)
    # Timestamps
    created_at      = db.Column(db.DateTime, default=datetime.utcnow)
    updated_at      = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)
    # Relationships
    creator         = db.relationship('User', foreign_keys=[created_by],  backref='created_docs')
    assignee        = db.relationship('User', foreign_keys=[assigned_to], backref='assigned_docs')
    company_rel     = db.relationship('Company', backref='documents')


class Contract(db.Model):
    id          = db.Column(db.Integer, primary_key=True)
    uid         = db.Column(db.String(36), unique=True, default=lambda: str(uuid.uuid4()))
    title       = db.Column(db.String(300), nullable=False)
    content     = db.Column(db.Text, default='')
    document_id = db.Column(db.Integer, db.ForeignKey('document.id'), nullable=True)
    party_a_id  = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=False)
    party_b_id  = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=True)
    company_id  = db.Column(db.Integer, db.ForeignKey('company.id'), nullable=True)
    status      = db.Column(db.String(20), default='draft')
    qr_token    = db.Column(db.String(64), unique=True, default=lambda: uuid.uuid4().hex)
    signed_a    = db.Column(db.Boolean, default=False)
    signed_b    = db.Column(db.Boolean, default=False)
    signed_at   = db.Column(db.DateTime, nullable=True)
    created_at  = db.Column(db.DateTime, default=datetime.utcnow)
    party_a     = db.relationship('User', foreign_keys=[party_a_id])
    party_b     = db.relationship('User', foreign_keys=[party_b_id])
    document    = db.relationship('Document')


class ActivityLog(db.Model):
    id         = db.Column(db.Integer, primary_key=True)
    user_id    = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=False)
    company_id = db.Column(db.Integer, db.ForeignKey('company.id'), nullable=True)
    action     = db.Column(db.String(100), nullable=False)
    details    = db.Column(db.Text, default='')
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    user       = db.relationship('User')


class SecurityEvent(db.Model):
    """Лог событий кибербезопасности."""
    id         = db.Column(db.Integer, primary_key=True)
    event_type = db.Column(db.String(50), nullable=False)   # login_ok, login_fail, brute_block, csrf_fail, pwd_change
    ip_address = db.Column(db.String(45), default='')
    user_agent = db.Column(db.String(300), default='')
    user_id    = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=True)
    details    = db.Column(db.Text, default='')
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    user       = db.relationship('User')


with app.app_context():
    db.create_all()


# ──────────────────────────────────────────────
# Helpers
# ──────────────────────────────────────────────
def cur_user():
    uid = session.get('user_id')
    return db.session.get(User, uid) if uid else None


def login_required(f):
    @wraps(f)
    def wrapper(*args, **kwargs):
        if 'user_id' not in session or not cur_user():
            session.clear()
            flash('Войдите, чтобы получить доступ.', 'error')
            return redirect(url_for('login'))
        return f(*args, **kwargs)
    return wrapper


def log_act(user_id, action, details='', company_id=None):
    db.session.add(ActivityLog(user_id=user_id, company_id=company_id,
                               action=action, details=details))
    db.session.commit()


def log_security(event_type, user_id=None, details=''):
    """Запись события безопасности."""
    db.session.add(SecurityEvent(
        event_type=event_type,
        ip_address=request.remote_addr or '',
        user_agent=(request.user_agent.string or '')[:300],
        user_id=user_id,
        details=details))
    db.session.commit()


def is_ip_locked(ip):
    """Проверяет, заблокирован ли IP за превышение попыток входа."""
    now = datetime.utcnow()
    cutoff = now - timedelta(seconds=LOCKOUT_SECONDS)
    _login_attempts[ip] = [t for t in _login_attempts[ip] if t > cutoff]
    return len(_login_attempts[ip]) >= MAX_LOGIN_ATTEMPTS


def record_failed_login(ip):
    _login_attempts[ip].append(datetime.utcnow())


def clear_login_attempts(ip):
    _login_attempts.pop(ip, None)


def validate_password(pw):
    """Минимум 8 символов, хотя бы одна буква и одна цифра."""
    if len(pw) < 8:
        return False, 'Пароль должен быть не менее 8 символов.'
    if not re.search(r'[A-Za-zА-Яа-яёЁ]', pw):
        return False, 'Пароль должен содержать хотя бы одну букву.'
    if not re.search(r'\d', pw):
        return False, 'Пароль должен содержать хотя бы одну цифру.'
    return True, ''


def generate_csrf_token():
    if '_csrf_token' not in session:
        session['_csrf_token'] = secrets.token_hex(32)
    return session['_csrf_token']


def check_csrf():
    token = request.form.get('_csrf_token') or request.headers.get('X-CSRF-Token', '')
    if not token or token != session.get('_csrf_token'):
        log_security('csrf_fail', session.get('user_id'), request.path)
        abort(403)


app.jinja_env.globals['csrf_token'] = generate_csrf_token


def active_membership(user):
    cid = session.get('active_company_id')
    if cid:
        m = Membership.query.filter_by(user_id=user.id, company_id=cid, status='approved').first()
        if m:
            return m
    m = Membership.query.filter_by(user_id=user.id, status='approved').first()
    if m:
        session['active_company_id'] = m.company_id
    return m


def av_url(user):
    if user.avatar_data:
        return url_for('user_avatar', uid=user.id)
    if user.avatar == DEFAULT_AVATAR:
        return url_for('static', filename=f'img/{DEFAULT_AVATAR}')
    return url_for('static', filename=f'img/avatars/{user.avatar}')


def make_qr_b64(data):
    if not QR_AVAILABLE:
        return ''
    qr = qrcode.QRCode(version=1, box_size=6, border=2)
    qr.add_data(data)
    qr.make(fit=True)
    img = qr.make_image(fill_color='black', back_color='white')
    buf = _io.BytesIO()
    img.save(buf, format='PNG')
    buf.seek(0)
    return _b64.b64encode(buf.read()).decode()


def save_upload(field, subfolder='uploads'):
    """Read an uploaded file into memory. Returns (unique_name, original_name, data, mime)."""
    f = request.files.get(field)
    if not f or f.filename == '':
        return None, None, None, None
    if not allowed_file(f.filename):
        return None, None, None, None
    original = f.filename
    ext = original.rsplit('.', 1)[1].lower()
    uname = f'{uuid.uuid4().hex}.{ext}'
    data = f.read()
    mime = f.mimetype or 'application/octet-stream'
    return uname, original, data, mime


def make_docx(title, text):
    """Generate .docx from text, return in-memory file data."""
    if not DOCX_AVAILABLE or not text:
        return None, None, None, None
    try:
        dx = DocxDocument()
        p = dx.add_paragraph()
        r = p.add_run(title)
        r.bold = True
        r.font.size = Pt(16)
        dx.add_paragraph('')
        for line in text.split('\n'):
            if line.strip():
                pr = dx.add_paragraph()
                rn = pr.add_run(line.strip())
                rn.font.size = Pt(12)
        dx.add_paragraph('')
        dx.add_paragraph().add_run('____________________').font.size = Pt(12)
        p2 = dx.add_paragraph()
        r2 = p2.add_run('Подпись')
        r2.bold = True
        r2.font.size = Pt(12)
        fname = f'{uuid.uuid4().hex}.docx'
        buf = BytesIO()
        dx.save(buf)
        return fname, f'{title}.docx', buf.getvalue(), 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    except Exception as e:
        print(f'[DOCX] {e}')
        return None, None, None, None


def generate_ai_text(prompt):
    """Generate text from Gemini when configured, otherwise fall back to Ollama."""
    if GEMINI_API_KEY:
        gemini_url = (
            'https://generativelanguage.googleapis.com/v1beta/models/'
            f'{GEMINI_MODEL}:generateContent?key={GEMINI_API_KEY}'
        )
        res = http_requests.post(gemini_url, json={
            'contents': [{'parts': [{'text': prompt}]}]
        }, timeout=180)
        res.raise_for_status()
        data = res.json()
        candidates = data.get('candidates', [])
        if candidates:
            content = candidates[0].get('content', {})
            parts = content.get('parts', [])
            text = ''.join(part.get('text', '') for part in parts).strip()
            if text:
                return text
        raise RuntimeError('Gemini не вернул текстовый ответ.')

    res = http_requests.post(OLLAMA_URL, json={
        'model': OLLAMA_MODEL, 'prompt': prompt, 'stream': False
    }, timeout=180)
    res.raise_for_status()
    result = res.json()
    text = result.get('response', '').strip()
    if not text:
        raise RuntimeError('Ollama не вернула текстовый ответ.')
    return text


STATUS_LABELS = {
    'draft': 'Черновик', 'sent': 'Отправлен', 'in_progress': 'В работе',
    'completed': 'Выполнен', 'approved': 'Утверждён', 'rejected': 'Отклонён',
    'archived': 'Архив'
}
PRIORITY_LABELS = {'task': 'Задание', 'informational': 'Информационный'}


# ──────────────────────────────────────────────
# Security middleware
# ──────────────────────────────────────────────
@app.before_request
def security_before():
    session.permanent = True  # enables PERMANENT_SESSION_LIFETIME
    # CSRF check on state-changing requests (POST/PUT/DELETE)
    if request.method in ('POST', 'PUT', 'DELETE'):
        # Skip CSRF for login, register (no session yet) and JSON API endpoints
        exempt = ['/login', '/register', '/api/']
        if not any(request.path.startswith(e) for e in exempt):
            check_csrf()


@app.after_request
def security_headers(response):
    response.headers['X-Content-Type-Options'] = 'nosniff'
    response.headers['X-Frame-Options'] = 'DENY'
    response.headers['X-XSS-Protection'] = '1; mode=block'
    response.headers['Referrer-Policy'] = 'strict-origin-when-cross-origin'
    response.headers['Permissions-Policy'] = 'camera=(), microphone=(), geolocation=()'
    if request.is_secure:
        response.headers['Strict-Transport-Security'] = 'max-age=31536000; includeSubDomains'
    return response


# ──────────────────────────────────────────────
# Auth
# ──────────────────────────────────────────────
@app.route('/')
def index():
    if 'user_id' in session:
        return redirect(url_for('dashboard'))
    return render_template('index.html')


@app.route('/register', methods=['GET', 'POST'])
def register():
    if request.method == 'POST':
        pw = request.form['password']
        ok, msg = validate_password(pw)
        if not ok:
            flash(msg, 'error')
            return render_template('register.html')
        u = User(username=request.form['username'],
                 email=request.form['email'],
                 password=generate_password_hash(pw))
        try:
            db.session.add(u)
            db.session.commit()
            log_security('register', u.id, u.email)
            flash('Регистрация успешна! Войдите.', 'success')
            return redirect(url_for('login'))
        except IntegrityError:
            db.session.rollback()
            flash('Email уже зарегистрирован.', 'error')
    return render_template('register.html')


@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        ip = request.remote_addr
        if is_ip_locked(ip):
            log_security('brute_block', None, f'IP {ip} заблокирован')
            flash('Слишком много попыток. Попробуйте через 5 минут.', 'error')
            return render_template('login.html')

        user = User.query.filter_by(email=request.form['email']).first()
        pw_ok = False
        if user:
            # Support both hashed and legacy plain-text passwords
            if user.password.startswith(('pbkdf2:', 'scrypt:')):
                pw_ok = check_password_hash(user.password, request.form['password'])
            else:
                pw_ok = (user.password == request.form['password'])
                if pw_ok:
                    # Auto-upgrade to hashed password
                    user.password = generate_password_hash(request.form['password'])
                    db.session.commit()

        if user and pw_ok:
            clear_login_attempts(ip)
            session.regenerate = True
            session['user_id']  = user.id
            session['email']    = user.email
            session['username'] = user.username
            session['avatar']   = user.avatar
            session['_login_time'] = datetime.utcnow().isoformat()
            log_security('login_ok', user.id)
            flash(f'Добро пожаловать, {user.username}!', 'welcome')
            return redirect(url_for('dashboard'))

        record_failed_login(ip)
        attempts_left = MAX_LOGIN_ATTEMPTS - len(_login_attempts.get(ip, []))
        log_security('login_fail', None, f'email={request.form.get("email","")} ip={ip}')
        if attempts_left > 0:
            flash(f'Неправильный email или пароль. Осталось попыток: {attempts_left}', 'error')
        else:
            flash('Аккаунт временно заблокирован на 5 минут.', 'error')
    return render_template('login.html')


@app.route('/logout', methods=['POST'])
def logout():
    uid = session.get('user_id')
    if uid:
        log_security('logout', uid)
    session.clear()
    flash('Вы вышли.', 'success')
    return redirect(url_for('login'))


# ──────────────────────────────────────────────
# Dashboard
# ──────────────────────────────────────────────
@app.route('/dashboard')
@login_required
def dashboard():
    user = cur_user()
    mem  = active_membership(user)
    company = mem.company if mem else None
    role    = mem.role    if mem else None

    all_companies = Company.query.all()
    user_mems = {m.company_id: m for m in Membership.query.filter_by(user_id=user.id).all()}

    my_docs = inbox_docs = []
    pending_reqs = []
    company_members = []
    activity = []
    contracts = []

    # Security stats for dashboard
    sec_events = SecurityEvent.query.filter_by(user_id=user.id)\
                    .order_by(SecurityEvent.created_at.desc()).limit(10).all()
    failed_logins_24h = SecurityEvent.query.filter(
        SecurityEvent.event_type == 'login_fail',
        SecurityEvent.created_at > datetime.utcnow() - timedelta(hours=24)
    ).count()
    last_login = SecurityEvent.query.filter_by(
        user_id=user.id, event_type='login_ok'
    ).order_by(SecurityEvent.created_at.desc()).first()

    if company:
        my_docs = Document.query.filter_by(
            created_by=user.id, company_id=company.id, is_archived=False
        ).order_by(Document.created_at.desc()).limit(20).all()

        inbox_docs = Document.query.filter_by(
            assigned_to=user.id, company_id=company.id, is_archived=False
        ).filter(Document.status != 'draft')\
         .order_by(Document.created_at.desc()).limit(20).all()

        company_members = Membership.query.filter_by(company_id=company.id, status='approved').all()

        activity = ActivityLog.query.filter_by(company_id=company.id)\
                       .order_by(ActivityLog.created_at.desc()).limit(15).all()

        contracts = Contract.query.filter(
            (Contract.party_a_id == user.id) | (Contract.party_b_id == user.id)
        ).order_by(Contract.created_at.desc()).limit(10).all()

        if role in ('admin', 'manager'):
            pending_reqs = Membership.query.filter_by(company_id=company.id, status='pending').all()

    return render_template('dashboard.html',
        user=user, username=user.username, user_email=user.email,
        user_avatar=av_url(user), company=company, role=role, membership=mem,
        all_companies=all_companies, user_memberships=user_mems,
        my_docs=my_docs, inbox_docs=inbox_docs,
        pending_requests=pending_reqs, company_members=company_members,
        activity=activity, contracts=contracts,
        sec_events=sec_events, failed_logins_24h=failed_logins_24h,
        last_login=last_login,
        can_admin=(role in ('admin', 'manager') if role else False),
        now=datetime.utcnow(), status_labels=STATUS_LABELS)


# ──────────────────────────────────────────────
# Company
# ──────────────────────────────────────────────
@app.route('/company/create', methods=['POST'])
@login_required
def company_create():
    user = cur_user()
    name = request.form.get('name', '').strip()
    industry = request.form.get('industry', '').strip()
    if not name:
        flash('Введите название компании.', 'error')
        return redirect(url_for('dashboard'))
    comp = Company(name=name, industry=industry, created_by=user.id)
    db.session.add(comp)
    db.session.flush()
    db.session.add(Membership(user_id=user.id, company_id=comp.id,
                              role='admin', status='approved'))
    db.session.commit()
    session['active_company_id'] = comp.id
    log_act(user.id, 'Создал компанию', name, comp.id)
    flash(f'Компания «{name}» создана!', 'success')
    return redirect(url_for('dashboard'))


@app.route('/company/<int:cid>/join', methods=['POST'])
@login_required
def company_join(cid):
    user = cur_user()
    if Membership.query.filter_by(user_id=user.id, company_id=cid).first():
        flash('Вы уже подали заявку или состоите в компании.', 'error')
        return redirect(url_for('dashboard'))
    db.session.add(Membership(user_id=user.id, company_id=cid,
                              role='worker', status='pending'))
    db.session.commit()
    log_act(user.id, 'Запрос на вступление', f'Company #{cid}', cid)
    flash('Запрос отправлен администратору.', 'success')
    return redirect(url_for('dashboard'))


@app.route('/company/<int:cid>/approve/<int:mid>', methods=['POST'])
@login_required
def company_approve(cid, mid):
    user = cur_user()
    my = Membership.query.filter_by(user_id=user.id, company_id=cid, status='approved').first()
    if not my or my.role not in ('admin', 'manager'):
        flash('Нет прав.', 'error')
        return redirect(url_for('dashboard'))
    t = db.session.get(Membership, mid)
    if not t or t.company_id != cid:
        flash('Заявка не найдена.', 'error')
        return redirect(url_for('dashboard'))
    t.status = 'approved'
    t.role = request.form.get('role', 'worker')
    db.session.commit()
    log_act(user.id, 'Одобрил заявку', f'{t.user.username} → {t.role}', cid)
    flash(f'{t.user.username} принят как {t.role}.', 'success')
    return redirect(url_for('dashboard'))


@app.route('/company/<int:cid>/reject/<int:mid>', methods=['POST'])
@login_required
def company_reject(cid, mid):
    user = cur_user()
    my = Membership.query.filter_by(user_id=user.id, company_id=cid, status='approved').first()
    if not my or my.role not in ('admin', 'manager'):
        flash('Нет прав.', 'error')
        return redirect(url_for('dashboard'))
    t = db.session.get(Membership, mid)
    if t and t.company_id == cid:
        t.status = 'rejected'
        db.session.commit()
        log_act(user.id, 'Отклонил заявку', t.user.username, cid)
    flash('Заявка отклонена.', 'success')
    return redirect(url_for('dashboard'))


@app.route('/company/switch/<int:cid>', methods=['POST'])
@login_required
def company_switch(cid):
    user = cur_user()
    m = Membership.query.filter_by(user_id=user.id, company_id=cid, status='approved').first()
    if m:
        session['active_company_id'] = cid
        flash(f'Активная компания: {m.company.name}', 'success')
    return redirect(url_for('dashboard'))


# ──────────────────────────────────────────────
# Documents list page
# ──────────────────────────────────────────────
@app.route('/documents')
@login_required
def documents_page():
    user = cur_user()
    mem = active_membership(user)
    if not mem:
        flash('Сначала создайте или присоединитесь к компании.', 'error')
        return redirect(url_for('dashboard'))
    company = mem.company

    # Visibility: admin/manager → all company docs; worker → own + assigned
    base = Document.query.filter_by(company_id=company.id)
    if mem.role not in ('admin', 'manager'):
        base = base.filter(or_(Document.assigned_to == user.id,
                                Document.created_by == user.id))

    docs     = base.filter_by(is_archived=False).order_by(Document.created_at.desc()).all()
    archived = base.filter_by(is_archived=True).order_by(Document.updated_at.desc()).limit(50).all()
    members  = Membership.query.filter_by(company_id=company.id, status='approved').all()
    contracts = Contract.query.filter_by(company_id=company.id)\
                    .order_by(Contract.created_at.desc()).all()

    return render_template('documents.html',
        user=user, username=user.username, user_email=user.email,
        user_avatar=av_url(user), company=company, role=mem.role,
        documents=docs, archived=archived, members=members,
        contracts=contracts,
        can_admin=(mem.role in ('admin', 'manager')),
        now=datetime.utcnow(), status_labels=STATUS_LABELS,
        priority_labels=PRIORITY_LABELS)


# ──────────────────────────────────────────────
# Document detail page
# ──────────────────────────────────────────────
@app.route('/document/<int:did>')
@login_required
def document_detail(did):
    user = cur_user()
    doc = db.session.get(Document, did) or abort(404)
    mem = active_membership(user)
    if not mem or mem.company_id != doc.company_id:
        abort(403)
    # Workers can only view docs they created or are assigned to
    if mem.role not in ('admin', 'manager'):
        if doc.created_by != user.id and doc.assigned_to != user.id:
            abort(403)

    now = datetime.utcnow()
    overdue = doc.deadline and doc.deadline < now and doc.status not in ('archived', 'approved')

    return render_template('document_detail.html',
        user=user, username=user.username, user_email=user.email,
        user_avatar=av_url(user), company=mem.company, role=mem.role,
        doc=doc, can_admin=(mem.role in ('admin', 'manager')),
        now=now, overdue=overdue,
        status_labels=STATUS_LABELS, priority_labels=PRIORITY_LABELS)


# ──────────────────────────────────────────────
# Document CRUD
# ──────────────────────────────────────────────
@app.route('/document/create', methods=['POST'])
@login_required
def document_create():
    user = cur_user()
    mem = active_membership(user)
    if not mem:
        flash('Нет активной компании.', 'error')
        return redirect(url_for('dashboard'))

    title       = request.form.get('title', 'Без названия').strip()
    description = request.form.get('description', '').strip()
    content     = request.form.get('content', '').strip()
    dtype       = request.form.get('doc_type', 'general')
    priority    = request.form.get('priority', 'task')
    assign      = request.form.get('assigned_to', type=int)
    deadline_s  = request.form.get('deadline', '').strip()

    deadline = None
    if deadline_s:
        for fmt in ('%Y-%m-%dT%H:%M', '%Y-%m-%d'):
            try:
                deadline = datetime.strptime(deadline_s, fmt)
                break
            except ValueError:
                pass

    doc = Document(
        title=title, description=description, content=content,
        doc_type=dtype, priority=priority,
        created_by=user.id, company_id=mem.company_id,
        assigned_to=assign if assign else None,
        deadline=deadline)

    # Handle file upload
    saved, orig = save_upload('attachment', 'uploads')
    if saved:
        doc.file_path = saved
        doc.file_name = orig
        doc.file_data = None
        doc.file_mime = ''
    elif content:
        # If AI text was given but no file — auto‑generate .docx
        saved, orig, file_data, file_mime = make_docx(title, content)
        if saved:
            doc.file_path = saved
            doc.file_name = orig
            doc.file_data = file_data
            doc.file_mime = file_mime

    db.session.add(doc)
    db.session.commit()
    log_act(user.id, 'Создал документ', title, mem.company_id)
    flash(f'Документ «{title}» создан.', 'success')
    return redirect(url_for('documents_page'))


@app.route('/document/<int:did>/send', methods=['POST'])
@login_required
def document_send(did):
    user = cur_user()
    doc = db.session.get(Document, did) or abort(404)
    mem = active_membership(user)
    if doc.created_by != user.id and (not mem or mem.role not in ('admin', 'manager')):
        flash('Нет прав.', 'error')
        return redirect(url_for('documents_page'))
    if not doc.assigned_to:
        flash('Назначьте исполнителя перед отправкой.', 'error')
        return redirect(url_for('document_detail', did=did))
    doc.status = 'sent'
    db.session.commit()
    log_act(user.id, 'Отправил документ',
            f'{doc.title} → {doc.assignee.username}', doc.company_id)
    flash(f'Документ «{doc.title}» отправлен → {doc.assignee.username}.', 'success')
    return redirect(url_for('document_detail', did=did))


@app.route('/document/<int:did>/complete', methods=['POST'])
@login_required
def document_complete(did):
    user = cur_user()
    doc = db.session.get(Document, did) or abort(404)
    if doc.assigned_to != user.id:
        flash('Этот документ не назначен вам.', 'error')
        return redirect(url_for('documents_page'))
    doc.completion_note = request.form.get('completion_note', '').strip()
    doc.status = 'completed'
    doc.completed_at = datetime.utcnow()
    saved, orig, file_data, file_mime = save_upload('response_file', 'uploads')
    if saved:
        doc.response_file = saved
        doc.response_name = orig
        doc.response_data = file_data
        doc.response_mime = file_mime
    db.session.commit()
    log_act(user.id, 'Выполнил задание', doc.title, doc.company_id)
    flash(f'Документ «{doc.title}» отмечен как выполненный.', 'success')
    return redirect(url_for('document_detail', did=did))


@app.route('/document/<int:did>/approve', methods=['POST'])
@login_required
def document_approve(did):
    user = cur_user()
    doc = db.session.get(Document, did) or abort(404)
    mem = Membership.query.filter_by(user_id=user.id, company_id=doc.company_id,
                                     status='approved').first()
    if not mem or mem.role not in ('admin', 'manager'):
        flash('Нет прав.', 'error')
        return redirect(url_for('documents_page'))
    doc.status = 'archived'
    doc.is_archived = True
    db.session.commit()
    log_act(user.id, 'Утвердил и архивировал', doc.title, doc.company_id)
    flash(f'Документ «{doc.title}» утверждён → архив.', 'success')
    return redirect(url_for('documents_page'))


@app.route('/document/<int:did>/reject', methods=['POST'])
@login_required
def document_reject(did):
    user = cur_user()
    doc = db.session.get(Document, did) or abort(404)
    mem = Membership.query.filter_by(user_id=user.id, company_id=doc.company_id,
                                     status='approved').first()
    if not mem or mem.role not in ('admin', 'manager'):
        flash('Нет прав.', 'error')
        return redirect(url_for('documents_page'))
    note = request.form.get('reject_note', '').strip()
    doc.status = 'rejected'
    doc.is_archived = False
    doc.completion_note = ''
    doc.completed_at = None
    if note:
        doc.ai_review_note = (doc.ai_review_note or '') + f'\n\n❌ Отклонено: {note}'
    db.session.commit()
    log_act(user.id, 'Отклонил документ', doc.title, doc.company_id)
    flash(f'Документ «{doc.title}» отклонён. Требуется переработка.', 'success')
    return redirect(url_for('document_detail', did=did))


@app.route('/document/<int:did>/acknowledge', methods=['POST'])
@login_required
def document_acknowledge(did):
    """For informational docs — worker marks as read → archive."""
    user = cur_user()
    doc = db.session.get(Document, did) or abort(404)
    if doc.assigned_to != user.id:
        flash('Нет прав.', 'error')
        return redirect(url_for('documents_page'))
    doc.status = 'archived'
    doc.is_archived = True
    doc.completed_at = datetime.utcnow()
    db.session.commit()
    log_act(user.id, 'Прочитал документ', doc.title, doc.company_id)
    flash(f'Документ «{doc.title}» прочитан → архив.', 'success')
    return redirect(url_for('documents_page'))


@app.route('/document/<int:did>/download')
@login_required
def document_download(did):
    doc = db.session.get(Document, did) or abort(404)
    if not doc.file_path and not doc.file_data:
        flash('Файл не прикреплён.', 'error')
        return redirect(url_for('document_detail', did=did))
    if doc.file_data:
        return send_file(BytesIO(doc.file_data), as_attachment=True,
                         download_name=doc.file_name or f'{doc.title}.docx',
                         mimetype=doc.file_mime or 'application/octet-stream')
    fpath = os.path.join(app.root_path, UPLOADS_FOLDER, doc.file_path)
    if not os.path.exists(fpath):
        flash('Файл не найден.', 'error')
        return redirect(url_for('document_detail', did=did))
    return send_file(fpath, as_attachment=True,
                     download_name=doc.file_name or f'{doc.title}.docx')


@app.route('/document/<int:did>/download-response')
@login_required
def document_download_response(did):
    doc = db.session.get(Document, did) or abort(404)
    if not doc.response_file and not doc.response_data:
        flash('Файл ответа не прикреплён.', 'error')
        return redirect(url_for('document_detail', did=did))
    if doc.response_data:
        return send_file(BytesIO(doc.response_data), as_attachment=True,
                         download_name=doc.response_name or 'response',
                         mimetype=doc.response_mime or 'application/octet-stream')
    fpath = os.path.join(app.root_path, UPLOADS_FOLDER, doc.response_file)
    if not os.path.exists(fpath):
        flash('Файл не найден.', 'error')
        return redirect(url_for('document_detail', did=did))
    return send_file(fpath, as_attachment=True,
                     download_name=doc.response_name or 'response')


# ──────────────────────────────────────────────
# AI Endpoints
# ──────────────────────────────────────────────
@app.route('/api/ai/generate', methods=['POST'])
@login_required
def ai_generate():
    data = request.get_json()
    from_name = data.get('from_name', '')
    to_name   = data.get('to_name', '')
    doc_type  = data.get('doc_type', 'документ')
    context   = data.get('context', '')
    now_str   = datetime.now().strftime('%d.%m.%Y %H:%M')
    prompt = (
        f'Ты — юридический помощник Kemel AI. Составь {doc_type} '
        f'между "{from_name}" и "{to_name}". Условия: {context}. '
        f'Дата: {now_str}. Текст должен быть формальным и подходить '
        f'для официального документа. Внизу место для подписи. '
        f'Только текст документа, без комментариев.'
    )
    try:
        return jsonify(success=True, text=generate_ai_text(prompt))
    except Exception as e:
        return jsonify(success=False, error=str(e))


@app.route('/api/ai/review', methods=['POST'])
@login_required
def ai_review():
    data = request.get_json()
    doc = db.session.get(Document, data.get('doc_id'))
    if not doc:
        return jsonify(success=False, error='Документ не найден.')

    # Build text to review
    review_text = f'Название: {doc.title}\n'
    if doc.description:
        review_text += f'Описание задания: {doc.description}\n'
    if doc.content:
        review_text += f'Содержание документа:\n{doc.content}\n'
    if doc.completion_note:
        review_text += f'\nОтвет исполнителя:\n{doc.completion_note}\n'

    prompt = (
        f'Ты — ИИ-аудитор антикоррупционной системы Kemel. Проверь документ:\n'
        f'{review_text}\n\n'
        f'Проверь:\n'
        f'1) Нет ли ложных цифр, поддельных сумм или подозрительных данных\n'
        f'2) Соответствуют ли суммы и условия реальности\n'
        f'3) Нет ли признаков подлога, фальсификации или коррупции\n'
        f'4) Корректно ли оформлен документ\n\n'
        f'Дай честную оценку надёжности от 0 до 100.\n'
        f'Если оценка ниже 50 — документ подозрительный, требует переделки.\n'
        f'Формат ответа:\nОЦЕНКА: X\nЗАМЕЧАНИЯ: ...'
    )
    try:
        text = generate_ai_text(prompt)
        score = 0
        for line in text.split('\n'):
            if 'ОЦЕНКА' in line.upper():
                try:
                    score = float(''.join(
                        c for c in line.split(':')[-1] if c.isdigit() or c == '.'))
                except ValueError:
                    pass
        doc.ai_review_note = text
        doc.ai_score = score
        if 0 < score < 50:
            doc.ai_flagged = True
            doc.status = 'rejected'
            doc.completion_note = ''
            doc.completed_at = None
            creator = db.session.get(User, doc.created_by)
            if creator:
                creator.reputation = max(0, creator.reputation - 2)
        db.session.commit()
        log_act(session['user_id'], 'ИИ проверил документ',
                f'{doc.title}: {score}%', doc.company_id)
        return jsonify(success=True, review=text, score=score,
                       new_status=doc.status, flagged=doc.ai_flagged)
    except Exception as e:
        return jsonify(success=False, error=str(e))


# ──────────────────────────────────────────────
# Contracts
# ──────────────────────────────────────────────
@app.route('/contract/create', methods=['POST'])
@login_required
def contract_create():
    user = cur_user()
    mem = active_membership(user)
    if not mem:
        flash('Нет активной компании.', 'error')
        return redirect(url_for('documents_page'))
    title   = request.form.get('title', 'Контракт')
    content = request.form.get('content', '')
    party_b = request.form.get('party_b_id', type=int)
    c = Contract(title=title, content=content, party_a_id=user.id,
                 party_b_id=party_b, company_id=mem.company_id, status='pending')
    db.session.add(c)
    db.session.commit()
    log_act(user.id, 'Создал контракт', title, mem.company_id)
    flash('Контракт создан.', 'success')
    return redirect(url_for('documents_page'))


@app.route('/contract/<token>')
def contract_view(token):
    c = Contract.query.filter_by(qr_token=token).first_or_404()
    qr_b64 = make_qr_b64(request.host_url + f'contract/{token}')
    return render_template('contract_sign.html', contract=c, qr_b64=qr_b64, token=token)


@app.route('/contract/<token>/sign', methods=['POST'])
@login_required
def contract_sign(token):
    user = cur_user()
    c = Contract.query.filter_by(qr_token=token).first_or_404()
    if user.id == c.party_a_id:
        c.signed_a = True
    elif user.id == c.party_b_id:
        c.signed_b = True
    else:
        flash('Вы не являетесь стороной контракта.', 'error')
        return redirect(url_for('contract_view', token=token))
    if c.signed_a and c.signed_b:
        c.status = 'completed'
        c.signed_at = datetime.utcnow()
    db.session.commit()
    log_act(user.id, 'Подписал контракт', c.title, c.company_id)
    flash('Контракт подписан.', 'success')
    return redirect(url_for('contract_view', token=token))


# ──────────────────────────────────────────────
# Avatar
# ──────────────────────────────────────────────
@app.route('/upload_avatar', methods=['POST'])
@login_required
def upload_avatar():
    if 'avatar' not in request.files or request.files['avatar'].filename == '':
        flash('Файл не выбран.', 'error')
        return redirect(url_for('dashboard'))
    f = request.files['avatar']
    user = cur_user()
    fname = secure_filename(f"{user.email.split('@')[0]}_{f.filename}")
    user.avatar_data = f.read()
    user.avatar_mime = f.mimetype or 'image/png'
    user.avatar = fname
    session['avatar'] = fname
    db.session.commit()
    flash('Аватар обновлён.', 'success')
    return redirect(url_for('dashboard'))


@app.route('/avatar/<int:uid>')
def user_avatar(uid):
    user = db.session.get(User, uid) or abort(404)
    if not user.avatar_data:
        abort(404)
    return send_file(BytesIO(user.avatar_data), mimetype=user.avatar_mime or 'image/png')


# ──────────────────────────────────────────────
if __name__ == '__main__':
    app.run(debug=True)
