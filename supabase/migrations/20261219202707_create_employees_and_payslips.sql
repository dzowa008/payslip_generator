/*
# Create employees and payslips tables

1. New Tables
- `employees`
  - `id` (uuid, primary key, auto-generated)
  - `employee_id` (text, unique business identifier e.g. "63M382735622G65")
  - `name` (text, employee full name)
  - `email` (text, may be empty)
  - `basic_salary` (numeric, monthly basic salary)
  - `allowance` (numeric, monthly allowances)
  - `deductions` (numeric, monthly deductions)
  - `created_at` (timestamp)
- `payslips`
  - `id` (uuid, primary key, auto-generated)
  - `employee_fk` (uuid, references employees.id, keeps history even if employee later edited)
  - `employee_name` (text snapshot of name at generation time)
  - `employee_code` (text snapshot of employee ID at generation time)
  - `period_month` (integer 1-12)
  - `period_year` (integer)
  - `basic_salary`, `allowance`, `deductions`, `net_salary` (numeric snapshots)
  - `company_name` (text, shown on the payslip)
  - `notes` (text, optional message printed on the payslip)
  - `created_at` (timestamp)
2. Security
- Single-tenant app with no sign-in: RLS enabled with anon + authenticated CRUD policies (data intentionally shared/public for this internal business tool).
- Grants for anon + authenticated so the Data API can reach the tables.
3. Notes
- No user_id columns: the user did not ask for accounts.
- Payslips store snapshot values so generated documents never change retroactively.
*/

CREATE TABLE IF NOT EXISTS employees (
  id uuid PRIMARY KEY DEFAULT gen_random_uuid(),
  employee_id text UNIQUE NOT NULL,
  name text NOT NULL,
  email text NOT NULL DEFAULT '',
  basic_salary numeric NOT NULL DEFAULT 0,
  allowance numeric NOT NULL DEFAULT 0,
  deductions numeric NOT NULL DEFAULT 0,
  created_at timestamptz NOT NULL DEFAULT now()
);

CREATE TABLE IF NOT EXISTS payslips (
  id uuid PRIMARY KEY DEFAULT gen_random_uuid(),
  employee_fk uuid NOT NULL REFERENCES employees(id) ON DELETE CASCADE,
  employee_name text NOT NULL,
  employee_code text NOT NULL,
  period_month integer NOT NULL,
  period_year integer NOT NULL,
  basic_salary numeric NOT NULL DEFAULT 0,
  allowance numeric NOT NULL DEFAULT 0,
  deductions numeric NOT NULL DEFAULT 0,
  net_salary numeric NOT NULL DEFAULT 0,
  company_name text NOT NULL DEFAULT 'GWAVAVA ENTERPRISE',
  notes text NOT NULL DEFAULT '',
  created_at timestamptz NOT NULL DEFAULT now()
);

CREATE INDEX IF NOT EXISTS payslips_employee_fk_idx ON payslips (employee_fk);

ALTER TABLE employees ENABLE ROW LEVEL SECURITY;
ALTER TABLE payslips ENABLE ROW LEVEL SECURITY;

GRANT SELECT, INSERT, UPDATE, DELETE ON employees TO anon, authenticated;
GRANT SELECT, INSERT, DELETE ON payslips TO anon, authenticated;

DROP POLICY IF EXISTS "Public read employees" ON employees;
CREATE POLICY "Public read employees" ON employees
FOR SELECT TO anon, authenticated USING (true);

DROP POLICY IF EXISTS "Public insert employees" ON employees;
CREATE POLICY "Public insert employees" ON employees
FOR INSERT TO anon, authenticated WITH CHECK (true);

DROP POLICY IF EXISTS "Public update employees" ON employees;
CREATE POLICY "Public update employees" ON employees
FOR UPDATE TO anon, authenticated USING (true) WITH CHECK (true);

DROP POLICY IF EXISTS "Public delete employees" ON employees;
CREATE POLICY "Public delete employees" ON employees
FOR DELETE TO anon, authenticated USING (true);

DROP POLICY IF EXISTS "Public read payslips" ON payslips;
CREATE POLICY "Public read payslips" ON payslips
FOR SELECT TO anon, authenticated USING (true);

DROP POLICY IF EXISTS "Public insert payslips" ON payslips;
CREATE POLICY "Public insert payslips" ON payslips
FOR INSERT TO anon, authenticated WITH CHECK (true);

DROP POLICY IF EXISTS "Public delete payslips" ON payslips;
CREATE POLICY "Public delete payslips" ON payslips
FOR DELETE TO anon, authenticated USING (true);

/* Seed the 5 employees from Book3.xlsx (stable keys are the employee_id values) */
INSERT INTO employees (employee_id, name, email, basic_salary, allowance, deductions) VALUES
  ('63M382735622G65', 'Melanie Dzowa', 'takundadzowa5@gmal.com', 700, 5, 201),
  ('63G311483575J48', 'Wayne Hardson', 'wayne@uncommon.org', 700, 2, 203),
  ('63K541722623D45', 'Vincent Mugondora', 'vincent@uncommon.org', 700, 7, 193),
  ('63S552752735U54', 'Decent Gwavava', 'decentgwavava@gmail.com', 1500, 10000, 150),
  ('63D462674247T43', 'Michel Bonde', 'michelbonde@gmail.com', 232, 42, 32)
ON CONFLICT (employee_id) DO NOTHING;