-- Chạy đoạn SQL này 1 lần trong Supabase SQL Editor khi deploy online
-- Sau đó dán SUPABASE_URL và SUPABASE_KEY (anon public key) vào Streamlit Secrets

CREATE TABLE IF NOT EXISTS users (
    id BIGSERIAL PRIMARY KEY,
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
    id BIGSERIAL PRIMARY KEY,
    user_id BIGINT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    title TEXT NOT NULL,
    file_name TEXT NOT NULL,
    total_actual DOUBLE PRECISION DEFAULT 0,
    total_budget DOUBLE PRECISION DEFAULT 0,
    status TEXT DEFAULT 'Tạm tính',
    tx_json TEXT NOT NULL,
    budget_json TEXT NOT NULL,
    overrides_json TEXT DEFAULT '{}',
    created_at TEXT NOT NULL,
    updated_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS chat_messages (
    id BIGSERIAL PRIMARY KEY,
    user_id BIGINT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    report_id BIGINT NOT NULL REFERENCES reports(id) ON DELETE CASCADE,
    role TEXT NOT NULL,
    message TEXT NOT NULL,
    created_at TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS user_rules (
    id BIGSERIAL PRIMARY KEY,
    user_id BIGINT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    keyword TEXT NOT NULL,
    category_code TEXT NOT NULL,
    UNIQUE(user_id, keyword)
);

-- Cấp quyền truy cập qua PostgREST API cho ứng dụng ExpenseGuard
ALTER TABLE users DISABLE ROW LEVEL SECURITY;
ALTER TABLE reports DISABLE ROW LEVEL SECURITY;
ALTER TABLE chat_messages DISABLE ROW LEVEL SECURITY;
ALTER TABLE user_rules DISABLE ROW LEVEL SECURITY;

GRANT ALL ON TABLE users, reports, chat_messages, user_rules TO anon, authenticated, service_role;
GRANT USAGE, SELECT ON ALL SEQUENCES IN SCHEMA public TO anon, authenticated, service_role;
