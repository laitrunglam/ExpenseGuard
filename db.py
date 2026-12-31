import hashlib
import hmac
import json
import os
import random
import secrets
import smtplib
import sqlite3
import urllib.parse
import urllib.request
from datetime import datetime
from email.mime.text import MIMEText
from typing import Dict, List, Optional, Tuple

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "data", "expenseguard.db")
ENV_PATH = os.path.join(BASE_DIR, ".env")


def _read_env(key: str) -> str:
    val = os.environ.get(key, "").strip()
    if val:
        return val
    # Also support Streamlit Cloud st.secrets if running on Streamlit Cloud
    try:
        import streamlit as st
        if key in st.secrets:
            return str(st.secrets[key]).strip()
    except Exception:
        pass
    if os.path.exists(ENV_PATH):
        with open(ENV_PATH, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                k, v = line.split("=", 1)
                if k.strip() == key:
                    return v.strip().strip('"').strip("'")
    return ""


def get_supabase_config() -> Tuple[str, str]:
    url = _read_env("SUPABASE_URL").rstrip("/")
    key = _read_env("SUPABASE_KEY")
    return url, key


def is_online_db() -> bool:
    url, key = get_supabase_config()
    return bool(url and key)


def hash_password(password: str, salt: Optional[str] = None) -> str:
    salt = salt or secrets.token_hex(16)
    dk = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt.encode("utf-8"), 120_000)
    return f"{salt}${dk.hex()}"


def verify_password(password: str, stored: str) -> bool:
    if "$" not in stored:
        return False
    salt, expected = stored.split("$", 1)
    candidate = hash_password(password, salt).split("$", 1)[1]
    return hmac.compare_digest(candidate, expected)


# ---------------------------------------------------------------------------
# Supabase PostgREST helper (pure stdlib urllib – zero extra dependencies)
# ---------------------------------------------------------------------------
def _sb_request(method: str, table: str, params: str = "", payload=None, merge_duplicates: bool = False):
    url, key = get_supabase_config()
    full_url = f"{url}/rest/v1/{table}" + (f"?{params}" if params else "")
    prefer = "return=representation,resolution=merge-duplicates" if merge_duplicates else "return=representation"
    headers = {
        "apikey": key,
        "Authorization": f"Bearer {key}",
        "Content-Type": "application/json",
        "Prefer": prefer,
    }
    data = json.dumps(payload, ensure_ascii=False).encode("utf-8") if payload is not None else None
    last_err = None
    for attempt in range(3):
        req = urllib.request.Request(full_url, data=data, headers=headers, method=method)
        try:
            with urllib.request.urlopen(req, timeout=20) as resp:
                raw = resp.read().decode("utf-8")
                return json.loads(raw) if raw else []
        except (urllib.error.URLError, TimeoutError, OSError) as err:
            last_err = err
            if attempt < 2:
                import time
                time.sleep(0.6 * (attempt + 1))
                continue
            raise last_err


# ---------------------------------------------------------------------------
# SQLite local initializer
# ---------------------------------------------------------------------------
def _sqlite_conn() -> sqlite3.Connection:
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    if is_online_db():
        # Tables are created via supabase_schema.sql on Supabase
        _ensure_demo_user()
        return

    with _sqlite_conn() as conn:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                email TEXT UNIQUE NOT NULL,
                password_hash TEXT NOT NULL,
                full_name TEXT NOT NULL,
                role TEXT DEFAULT 'Giảng viên CNTT',
                org TEXT DEFAULT 'Rikkei Education',
                phone TEXT DEFAULT '',
                avatar_b64 TEXT DEFAULT '',
                created_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS reports (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                title TEXT NOT NULL,
                file_name TEXT NOT NULL,
                total_actual REAL DEFAULT 0,
                total_budget REAL DEFAULT 0,
                status TEXT DEFAULT 'Tạm tính',
                tx_json TEXT NOT NULL,
                budget_json TEXT NOT NULL,
                overrides_json TEXT DEFAULT '{}',
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS chat_messages (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                report_id INTEGER NOT NULL,
                role TEXT NOT NULL,
                message TEXT NOT NULL,
                created_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS user_rules (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                keyword TEXT NOT NULL,
                category_code TEXT NOT NULL,
                UNIQUE(user_id, keyword)
            );
            """
        )
        # Safe migration for existing SQLite databases missing avatar_b64
        cols = [r["name"] for r in conn.execute("PRAGMA table_info(users)").fetchall()]
        if "avatar_b64" not in cols:
            conn.execute("ALTER TABLE users ADD COLUMN avatar_b64 TEXT DEFAULT ''")
    _ensure_demo_user()


def _ensure_demo_user():
    """Không còn tạo sẵn tài khoản có mật khẩu cố định trong mã nguồn (bảo mật)."""
    return


GUEST_EMAIL_DOMAIN = "guest.expenseguard.local"


def is_guest_email(email: str) -> bool:
    return str(email or "").strip().lower().endswith("@" + GUEST_EMAIL_DOMAIN)


def create_guest_user() -> Optional[Dict]:
    """Tạo 1 tài khoản dùng thử riêng cho từng lượt khách (không ai dùng chung với ai)."""
    import secrets
    tag = secrets.token_hex(4)
    ok, _, user = register_user(
        email=f"khach-{tag}@{GUEST_EMAIL_DOMAIN}",
        password=secrets.token_urlsafe(18),
        full_name=f"Khách dùng thử {tag[:4].upper()}",
        role="Khách dùng thử",
        org="Doanh nghiệp SME",
        phone="",
    )
    return user if ok else None


def change_password(user_id: int, old_password: str, new_password: str) -> Tuple[bool, str]:
    if len(new_password) < 6:
        return False, "Mật khẩu mới cần tối thiểu 6 ký tự."
    if is_online_db():
        rows = _sb_request("GET", "users", urllib.parse.urlencode({"id": f"eq.{user_id}", "select": "*"}))
        user = rows[0] if rows else None
    else:
        with _sqlite_conn() as conn:
            row = conn.execute("SELECT * FROM users WHERE id = ?", (user_id,)).fetchone()
            user = dict(row) if row else None
    if not user:
        return False, "Không tìm thấy tài khoản."
    if not verify_password(old_password, user["password_hash"]):
        return False, "Mật khẩu hiện tại chưa đúng."
    set_password(user_id, new_password)
    return True, "Đã đổi mật khẩu thành công!"


def set_password(user_id: int, new_password: str):
    pw_hash = hash_password(new_password)
    if is_online_db():
        _sb_request("PATCH", "users", urllib.parse.urlencode({"id": f"eq.{user_id}"}), payload={"password_hash": pw_hash})
        return
    with _sqlite_conn() as conn:
        conn.execute("UPDATE users SET password_hash = ? WHERE id = ?", (pw_hash, user_id))


# ---------------------------------------------------------------------------
# Users & Auth
# ---------------------------------------------------------------------------
def get_user_by_email(email: str) -> Optional[Dict]:
    email_clean = email.strip().lower()
    if is_online_db():
        q = urllib.parse.urlencode({"email": f"eq.{email_clean}", "select": "*"})
        rows = _sb_request("GET", "users", q)
        return rows[0] if rows else None
    with _sqlite_conn() as conn:
        row = conn.execute("SELECT * FROM users WHERE email = ?", (email_clean,)).fetchone()
        return dict(row) if row else None


def register_user(email: str, password: str, full_name: str, role: str = "Kế toán / Quản lý", org: str = "", phone: str = "") -> Tuple[bool, str, Optional[Dict]]:
    email_clean = email.strip().lower()
    if not email_clean or "@" not in email_clean:
        return False, "Email không hợp lệ.", None
    if len(password) < 6:
        return False, "Mật khẩu cần tối thiểu 6 ký tự.", None
    if get_user_by_email(email_clean):
        return False, "Email này đã được đăng ký.", None

    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    pw_hash = hash_password(password)
    if is_online_db():
        rows = _sb_request("POST", "users", payload={
            "email": email_clean,
            "password_hash": pw_hash,
            "full_name": full_name.strip() or email_clean.split("@")[0],
            "role": role.strip(),
            "org": org.strip(),
            "phone": phone.strip(),
            "created_at": now,
        })
        return True, "Đăng ký thành công!", rows[0] if rows else None

    with _sqlite_conn() as conn:
        cur = conn.execute(
            "INSERT INTO users (email, password_hash, full_name, role, org, phone, created_at) VALUES (?, ?, ?, ?, ?, ?, ?)",
            (email_clean, pw_hash, full_name.strip() or email_clean.split("@")[0], role.strip(), org.strip(), phone.strip(), now),
        )
        user_id = cur.lastrowid
        row = conn.execute("SELECT * FROM users WHERE id = ?", (user_id,)).fetchone()
        return True, "Đăng ký thành công!", dict(row)


def authenticate_user(email: str, password: str) -> Tuple[bool, str, Optional[Dict]]:
    user = get_user_by_email(email)
    if not user:
        return False, "Không tìm thấy tài khoản với email này.", None
    if not verify_password(password, user["password_hash"]):
        return False, "Mật khẩu chưa chính xác.", None
    return True, "Đăng nhập thành công!", user


def update_user_profile(user_id: int, full_name: str, role: str, org: str, phone: str, avatar_b64: Optional[str] = None) -> Optional[Dict]:
    payload = {
        "full_name": full_name.strip(),
        "role": role.strip(),
        "org": org.strip(),
        "phone": phone.strip(),
    }
    if avatar_b64 is not None:
        payload["avatar_b64"] = avatar_b64

    if is_online_db():
        q = urllib.parse.urlencode({"id": f"eq.{user_id}"})
        rows = _sb_request("PATCH", "users", q, payload=payload)
        return rows[0] if rows else None
    with _sqlite_conn() as conn:
        if avatar_b64 is not None:
            conn.execute(
                "UPDATE users SET full_name = ?, role = ?, org = ?, phone = ?, avatar_b64 = ? WHERE id = ?",
                (payload["full_name"], payload["role"], payload["org"], payload["phone"], avatar_b64, user_id),
            )
        else:
            conn.execute(
                "UPDATE users SET full_name = ?, role = ?, org = ?, phone = ? WHERE id = ?",
                (payload["full_name"], payload["role"], payload["org"], payload["phone"], user_id),
            )
        row = conn.execute("SELECT * FROM users WHERE id = ?", (user_id,)).fetchone()
        return dict(row) if row else None


def generate_otp() -> str:
    return f"{random.randint(100000, 999999)}"


def send_otp_email(to_email: str, otp_code: str) -> Tuple[bool, str]:
    """
    Send 6-digit OTP via Gmail SMTP if SMTP_EMAIL & SMTP_APP_PASSWORD are set.
    Otherwise returns (True, 'DEMO_MODE') so user can test immediately locally.
    """
    smtp_email = _read_env("SMTP_EMAIL")
    smtp_pass = _read_env("SMTP_APP_PASSWORD")
    if not smtp_email or not smtp_pass:
        return True, "DEMO_MODE"

    try:
        body = (
            f"Xin chào,\n\n"
            f"Mã xác thực OTP để đăng ký tài khoản ExpenseGuard của bạn là: {otp_code}\n"
            f"Mã có hiệu lực trong 5 phút. Vui lòng không chia sẻ mã này cho người khác.\n\n"
            f"Trân trọng,\nExpenseGuard – Rikkei Education"
        )
        msg = MIMEText(body, "plain", "utf-8")
        msg["Subject"] = f"[ExpenseGuard] Mã xác thực OTP: {otp_code}"
        msg["From"] = smtp_email
        msg["To"] = to_email.strip()
        with smtplib.SMTP_SSL("smtp.gmail.com", 465, timeout=12) as server:
            server.login(smtp_email, smtp_pass)
            server.sendmail(smtp_email, [to_email.strip()], msg.as_string())
        return True, "SENT_EMAIL"
    except Exception as e:
        return False, f"Lỗi gửi email OTP: {e}"


# ---------------------------------------------------------------------------
# Reports History (per user)
# ---------------------------------------------------------------------------
def list_user_reports(user_id: int) -> List[Dict]:
    if is_online_db():
        q = urllib.parse.urlencode({"user_id": f"eq.{user_id}", "order": "updated_at.desc", "select": "id,title,file_name,total_actual,total_budget,status,created_at,updated_at"})
        return _sb_request("GET", "reports", q)
    with _sqlite_conn() as conn:
        rows = conn.execute(
            "SELECT id, title, file_name, total_actual, total_budget, status, created_at, updated_at "
            "FROM reports WHERE user_id = ? ORDER BY updated_at DESC",
            (user_id,),
        ).fetchall()
        return [dict(r) for r in rows]


def get_report(report_id: int, user_id: int) -> Optional[Dict]:
    if is_online_db():
        q = urllib.parse.urlencode({"id": f"eq.{report_id}", "user_id": f"eq.{user_id}", "select": "*"})
        rows = _sb_request("GET", "reports", q)
        return rows[0] if rows else None
    with _sqlite_conn() as conn:
        row = conn.execute("SELECT * FROM reports WHERE id = ? AND user_id = ?", (report_id, user_id)).fetchone()
        return dict(row) if row else None


def save_report(
    user_id: int,
    title: str,
    file_name: str,
    total_actual: float,
    total_budget: float,
    status: str,
    tx_records: list,
    budget_records: list,
    overrides: dict,
    report_id: Optional[int] = None,
) -> int:
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    tx_json = json.dumps(tx_records, ensure_ascii=False, default=str)
    budget_json = json.dumps(budget_records, ensure_ascii=False, default=str)
    ov_json = json.dumps(overrides, ensure_ascii=False)

    if is_online_db():
        if report_id:
            q = urllib.parse.urlencode({"id": f"eq.{report_id}", "user_id": f"eq.{user_id}"})
            _sb_request("PATCH", "reports", q, payload={
                "total_actual": float(total_actual),
                "total_budget": float(total_budget),
                "status": status,
                "tx_json": tx_json,
                "budget_json": budget_json,
                "overrides_json": ov_json,
                "updated_at": now,
            })
            return report_id
        rows = _sb_request("POST", "reports", payload={
            "user_id": user_id,
            "title": title,
            "file_name": file_name,
            "total_actual": float(total_actual),
            "total_budget": float(total_budget),
            "status": status,
            "tx_json": tx_json,
            "budget_json": budget_json,
            "overrides_json": ov_json,
            "created_at": now,
            "updated_at": now,
        })
        return int(rows[0]["id"])

    with _sqlite_conn() as conn:
        if report_id:
            conn.execute(
                "UPDATE reports SET total_actual=?, total_budget=?, status=?, tx_json=?, budget_json=?, overrides_json=?, updated_at=? "
                "WHERE id=? AND user_id=?",
                (float(total_actual), float(total_budget), status, tx_json, budget_json, ov_json, now, report_id, user_id),
            )
            return report_id
        cur = conn.execute(
            "INSERT INTO reports (user_id, title, file_name, total_actual, total_budget, status, tx_json, budget_json, overrides_json, created_at, updated_at) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (user_id, title, file_name, float(total_actual), float(total_budget), status, tx_json, budget_json, ov_json, now, now),
        )
        return int(cur.lastrowid)


def delete_report(report_id: int, user_id: int):
    if is_online_db():
        _sb_request("DELETE", "chat_messages", urllib.parse.urlencode({"report_id": f"eq.{report_id}", "user_id": f"eq.{user_id}"}))
        _sb_request("DELETE", "reports", urllib.parse.urlencode({"id": f"eq.{report_id}", "user_id": f"eq.{user_id}"}))
        return
    with _sqlite_conn() as conn:
        conn.execute("DELETE FROM chat_messages WHERE report_id = ? AND user_id = ?", (report_id, user_id))
        conn.execute("DELETE FROM reports WHERE id = ? AND user_id = ?", (report_id, user_id))


# ---------------------------------------------------------------------------
# Chat History (per user & report)
# ---------------------------------------------------------------------------
def get_chat_messages(user_id: int, report_id: int) -> List[Tuple[str, str]]:
    if is_online_db():
        q = urllib.parse.urlencode({"user_id": f"eq.{user_id}", "report_id": f"eq.{report_id}", "order": "id.asc", "select": "role,message"})
        rows = _sb_request("GET", "chat_messages", q)
        return [(r["role"], r["message"]) for r in rows]
    with _sqlite_conn() as conn:
        rows = conn.execute(
            "SELECT role, message FROM chat_messages WHERE user_id = ? AND report_id = ? ORDER BY id ASC",
            (user_id, report_id),
        ).fetchall()
        return [(r["role"], r["message"]) for r in rows]


def append_chat_message(user_id: int, report_id: int, role: str, message: str):
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    if is_online_db():
        _sb_request("POST", "chat_messages", payload={
            "user_id": user_id, "report_id": report_id, "role": role, "message": message, "created_at": now
        })
        return
    with _sqlite_conn() as conn:
        conn.execute(
            "INSERT INTO chat_messages (user_id, report_id, role, message, created_at) VALUES (?, ?, ?, ?, ?)",
            (user_id, report_id, role, message, now),
        )


# ---------------------------------------------------------------------------
# Custom Rules (per user)
# ---------------------------------------------------------------------------
def get_user_rules(user_id: int) -> Dict[str, str]:
    if is_online_db():
        q = urllib.parse.urlencode({"user_id": f"eq.{user_id}", "select": "keyword,category_code"})
        rows = _sb_request("GET", "user_rules", q)
        return {r["keyword"]: r["category_code"] for r in rows}
    with _sqlite_conn() as conn:
        rows = conn.execute("SELECT keyword, category_code FROM user_rules WHERE user_id = ?", (user_id,)).fetchall()
        return {r["keyword"]: r["category_code"] for r in rows}


def upsert_user_rule(user_id: int, keyword: str, category_code: str):
    kw = keyword.strip().lower()
    if not kw:
        return
    if is_online_db():
        _sb_request("POST", "user_rules", params="on_conflict=user_id,keyword", payload={
            "user_id": user_id, "keyword": kw, "category_code": category_code
        }, merge_duplicates=True)
        return
    with _sqlite_conn() as conn:
        conn.execute(
            "INSERT INTO user_rules (user_id, keyword, category_code) VALUES (?, ?, ?) "
            "ON CONFLICT(user_id, keyword) DO UPDATE SET category_code=excluded.category_code",
            (user_id, kw, category_code),
        )


def clear_user_rules(user_id: int):
    if is_online_db():
        _sb_request("DELETE", "user_rules", urllib.parse.urlencode({"user_id": f"eq.{user_id}"}))
        return
    with _sqlite_conn() as conn:
        conn.execute("DELETE FROM user_rules WHERE user_id = ?", (user_id,))
