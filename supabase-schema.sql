-- IVS Timeclock Database Schema for Supabase
-- Run this in the Supabase SQL Editor

-- Enable UUID extension
CREATE EXTENSION IF NOT EXISTS "uuid-ossp";

-- ============================================
-- USERS TABLE
-- ============================================
CREATE TABLE users (
  id BIGSERIAL PRIMARY KEY,
  username TEXT UNIQUE NOT NULL,
  password TEXT NOT NULL,
  name TEXT NOT NULL,
  role TEXT NOT NULL CHECK (role IN ('admin', 'manager', 'timekeeper', 'employee')),
  title TEXT DEFAULT '',
  location_id BIGINT,
  manager_id BIGINT REFERENCES users(id) ON DELETE SET NULL,
  earn_code_id BIGINT,
  employee_number TEXT DEFAULT '',
  created_at TIMESTAMPTZ DEFAULT NOW(),
  updated_at TIMESTAMPTZ DEFAULT NOW()
);

-- ============================================
-- LOCATIONS TABLE
-- ============================================
CREATE TABLE locations (
  id BIGSERIAL PRIMARY KEY,
  name TEXT NOT NULL,
  address TEXT DEFAULT '',
  created_at TIMESTAMPTZ DEFAULT NOW()
);

-- Add foreign key for location after locations table exists
ALTER TABLE users ADD CONSTRAINT fk_user_location 
  FOREIGN KEY (location_id) REFERENCES locations(id) ON DELETE SET NULL;

-- ============================================
-- EARN CODES TABLE
-- ============================================
CREATE TABLE earn_codes (
  id BIGSERIAL PRIMARY KEY,
  code TEXT UNIQUE NOT NULL,
  name TEXT NOT NULL,
  overtime_rule TEXT NOT NULL CHECK (overtime_rule IN ('weekly', 'daily', 'none')),
  holiday_new_years BOOLEAN DEFAULT true,
  holiday_memorial_day BOOLEAN DEFAULT true,
  holiday_july_4th BOOLEAN DEFAULT true,
  holiday_labor_day BOOLEAN DEFAULT true,
  holiday_thanksgiving BOOLEAN DEFAULT true,
  holiday_christmas BOOLEAN DEFAULT true,
  active BOOLEAN DEFAULT true,
  created_at TIMESTAMPTZ DEFAULT NOW()
);

-- Add foreign key for earn_code after earn_codes table exists
ALTER TABLE users ADD CONSTRAINT fk_user_earn_code 
  FOREIGN KEY (earn_code_id) REFERENCES earn_codes(id) ON DELETE SET NULL;

-- ============================================
-- PUNCHES TABLE
-- ============================================
CREATE TABLE punches (
  id BIGSERIAL PRIMARY KEY,
  user_id BIGINT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
  type TEXT NOT NULL CHECK (type IN ('in', 'out')),
  timestamp BIGINT NOT NULL,
  late_note TEXT,
  created_at TIMESTAMPTZ DEFAULT NOW()
);

CREATE INDEX idx_punches_user_id ON punches(user_id);
CREATE INDEX idx_punches_timestamp ON punches(timestamp);

-- ============================================
-- SCHEDULES TABLE
-- ============================================
CREATE TABLE schedules (
  id BIGSERIAL PRIMARY KEY,
  user_id BIGINT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
  day_of_week INTEGER NOT NULL CHECK (day_of_week >= 0 AND day_of_week <= 6),
  start_time TEXT NOT NULL,
  end_time TEXT NOT NULL,
  created_at TIMESTAMPTZ DEFAULT NOW(),
  UNIQUE(user_id, day_of_week)
);

CREATE INDEX idx_schedules_user_id ON schedules(user_id);

-- ============================================
-- APPROVALS TABLE
-- ============================================
CREATE TABLE approvals (
  id BIGSERIAL PRIMARY KEY,
  user_id BIGINT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
  week_start BIGINT NOT NULL,
  approved_by BIGINT REFERENCES users(id) ON DELETE SET NULL,
  approved_at BIGINT,
  approver_name TEXT,
  processed_at BIGINT,
  processed_by BIGINT REFERENCES users(id) ON DELETE SET NULL,
  processed_by_name TEXT,
  created_at TIMESTAMPTZ DEFAULT NOW(),
  UNIQUE(user_id, week_start)
);

CREATE INDEX idx_approvals_user_id ON approvals(user_id);
CREATE INDEX idx_approvals_week_start ON approvals(week_start);

-- ============================================
-- PTO ENTRIES TABLE
-- ============================================
CREATE TABLE pto_entries (
  id BIGSERIAL PRIMARY KEY,
  user_id BIGINT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
  date BIGINT NOT NULL,
  hours DECIMAL(4,2) NOT NULL,
  created_at TIMESTAMPTZ DEFAULT NOW()
);

CREATE INDEX idx_pto_user_id ON pto_entries(user_id);

-- ============================================
-- NOTIFICATIONS TABLE
-- ============================================
CREATE TABLE notifications (
  id BIGSERIAL PRIMARY KEY,
  user_id BIGINT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
  message TEXT NOT NULL,
  type TEXT DEFAULT 'approval',
  read_by BIGINT[] DEFAULT '{}',
  created_at TIMESTAMPTZ DEFAULT NOW()
);

CREATE INDEX idx_notifications_user_id ON notifications(user_id);

-- ============================================
-- MISSED PUNCH ISSUES TABLE
-- ============================================
CREATE TABLE missed_punch_issues (
  id BIGSERIAL PRIMARY KEY,
  user_id BIGINT NOT NULL REFERENCES users(id) ON DELETE CASCADE,
  date BIGINT NOT NULL,
  punch_count INTEGER NOT NULL,
  employee_note TEXT,
  resolved_at BIGINT,
  resolved_by BIGINT REFERENCES users(id) ON DELETE SET NULL,
  resolved_by_name TEXT,
  created_at TIMESTAMPTZ DEFAULT NOW()
);

CREATE INDEX idx_missed_punch_user_id ON missed_punch_issues(user_id);

-- ============================================
-- INSERT DEFAULT DATA
-- ============================================

-- Insert default earn codes
INSERT INTO earn_codes (code, name, overtime_rule, holiday_new_years, holiday_memorial_day, holiday_july_4th, holiday_labor_day, holiday_thanksgiving, holiday_christmas, active) VALUES
  ('OFFICE', 'Office', 'weekly', true, true, true, true, true, true, true),
  ('SHOP', 'Shop', 'daily', true, true, true, true, true, true, true),
  ('PARTTM', 'Part Time', 'weekly', false, false, false, false, false, false, true),
  ('SALARY', 'Salary Exempt', 'none', true, true, true, true, true, true, true);

-- Insert default admin user
INSERT INTO users (username, password, name, role, title) VALUES
  ('admin', '1vshdp4ss!', 'Admin', 'admin', '');

-- ============================================
-- ROW LEVEL SECURITY (RLS) POLICIES
-- ============================================

-- Enable RLS on all tables
ALTER TABLE users ENABLE ROW LEVEL SECURITY;
ALTER TABLE locations ENABLE ROW LEVEL SECURITY;
ALTER TABLE earn_codes ENABLE ROW LEVEL SECURITY;
ALTER TABLE punches ENABLE ROW LEVEL SECURITY;
ALTER TABLE schedules ENABLE ROW LEVEL SECURITY;
ALTER TABLE approvals ENABLE ROW LEVEL SECURITY;
ALTER TABLE pto_entries ENABLE ROW LEVEL SECURITY;
ALTER TABLE notifications ENABLE ROW LEVEL SECURITY;
ALTER TABLE missed_punch_issues ENABLE ROW LEVEL SECURITY;

-- For simplicity, allow all operations for authenticated users
-- In production, you'd want more granular policies based on roles

CREATE POLICY "Allow all for authenticated users" ON users FOR ALL USING (true);
CREATE POLICY "Allow all for authenticated users" ON locations FOR ALL USING (true);
CREATE POLICY "Allow all for authenticated users" ON earn_codes FOR ALL USING (true);
CREATE POLICY "Allow all for authenticated users" ON punches FOR ALL USING (true);
CREATE POLICY "Allow all for authenticated users" ON schedules FOR ALL USING (true);
CREATE POLICY "Allow all for authenticated users" ON approvals FOR ALL USING (true);
CREATE POLICY "Allow all for authenticated users" ON pto_entries FOR ALL USING (true);
CREATE POLICY "Allow all for authenticated users" ON notifications FOR ALL USING (true);
CREATE POLICY "Allow all for authenticated users" ON missed_punch_issues FOR ALL USING (true);

-- ============================================
-- USEFUL VIEWS
-- ============================================

-- View for users with their location and earn code names
CREATE VIEW users_with_details AS
SELECT 
  u.*,
  l.name as location_name,
  ec.code as earn_code,
  ec.name as earn_code_name,
  m.name as manager_name
FROM users u
LEFT JOIN locations l ON u.location_id = l.id
LEFT JOIN earn_codes ec ON u.earn_code_id = ec.id
LEFT JOIN users m ON u.manager_id = m.id;

-- ============================================
-- FUNCTIONS FOR REAL-TIME UPDATES
-- ============================================

-- Function to update the updated_at timestamp
CREATE OR REPLACE FUNCTION update_updated_at_column()
RETURNS TRIGGER AS $$
BEGIN
  NEW.updated_at = NOW();
  RETURN NEW;
END;
$$ language 'plpgsql';

-- Trigger for users table
CREATE TRIGGER update_users_updated_at
  BEFORE UPDATE ON users
  FOR EACH ROW
  EXECUTE FUNCTION update_updated_at_column();
