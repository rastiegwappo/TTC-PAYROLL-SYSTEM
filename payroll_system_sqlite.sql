-- SQLite3 Payroll System Schema

CREATE TABLE IF NOT EXISTS admins (
    admin_id INTEGER PRIMARY KEY AUTOINCREMENT,
    username TEXT UNIQUE NOT NULL,
    password TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS payroll_cycles (
    cycle_id INTEGER PRIMARY KEY AUTOINCREMENT,
    cycle_start DATE NOT NULL,
    cycle_end DATE NOT NULL,
    is_active INTEGER NOT NULL DEFAULT 1,
    payslip_cutoff_start DATE,
    payslip_cutoff_end DATE,
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS teachers (
    teacher_id INTEGER PRIMARY KEY AUTOINCREMENT,
    first_name TEXT NOT NULL,
    last_name TEXT NOT NULL,
    ttc_name TEXT NOT NULL DEFAULT '',
    position TEXT NOT NULL,
    status TEXT NOT NULL DEFAULT 'Active',
    category TEXT NOT NULL,
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS payrolls (
    payroll_id INTEGER PRIMARY KEY AUTOINCREMENT,
    teacher_id INTEGER,
    cycle_id INTEGER,
    type_id INTEGER,
    cut_off_date DATE,
    num_book_class REAL DEFAULT 0,
    lock_system REAL DEFAULT 0,
    no_book_assured REAL DEFAULT 0,
    num_ot REAL DEFAULT 0,
    class_refund REAL DEFAULT 0,
    total_book_class REAL DEFAULT 0,
    rate REAL DEFAULT 0,
    incentives REAL DEFAULT 0,
    nd REAL DEFAULT 0,
    trainings REAL DEFAULT 0,
    duties REAL DEFAULT 0,
    total_earnings REAL DEFAULT 0,
    bc_penalties REAL DEFAULT 0,
    qc REAL DEFAULT 0,
    loan REAL DEFAULT 0,
    canteen REAL DEFAULT 0,
    ttc_savings REAL DEFAULT 0,
    ca REAL DEFAULT 0,
    avon_pc REAL DEFAULT 0,
    others REAL DEFAULT 0,
    total_deductions REAL DEFAULT 0,
    net_pay REAL DEFAULT 0,
    updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    UNIQUE(teacher_id, cycle_id),
    FOREIGN KEY(teacher_id) REFERENCES teachers(teacher_id) ON DELETE SET NULL,
    FOREIGN KEY(cycle_id) REFERENCES payroll_cycles(cycle_id) ON DELETE CASCADE,
    FOREIGN KEY(type_id) REFERENCES payroll_types(type_id) ON DELETE SET NULL
);

CREATE TABLE IF NOT EXISTS payroll_types (
    type_id INTEGER PRIMARY KEY,
    type_name TEXT UNIQUE NOT NULL
);

INSERT OR IGNORE INTO payroll_types (type_id, type_name) VALUES
(1, 'PM Shift'),
(2, 'Special Shift'),
(3, 'Trainer and Leaders');

CREATE TABLE IF NOT EXISTS payroll_history (
    history_id INTEGER PRIMARY KEY AUTOINCREMENT,
    payroll_id INTEGER,
    teacher_id INTEGER,
    teacher_name TEXT,
    cycle_id INTEGER,
    category TEXT,
    action TEXT NOT NULL,
    action_date TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY(payroll_id) REFERENCES payrolls(payroll_id) ON DELETE SET NULL
);

CREATE TABLE IF NOT EXISTS payroll_snapshots (
    snapshot_id INTEGER PRIMARY KEY AUTOINCREMENT,
    teacher_id INTEGER,
    teacher_name TEXT,
    ttc_name TEXT,
    cycle_id INTEGER,
    category TEXT NOT NULL,
    cut_off_date DATE,
    bc_penalties REAL DEFAULT 0,
    qc REAL DEFAULT 0,
    loan REAL DEFAULT 0,
    canteen REAL DEFAULT 0,
    ttc_savings REAL DEFAULT 0,
    ca REAL DEFAULT 0,
    avon_pc REAL DEFAULT 0,
    others REAL DEFAULT 0,
    total_earnings REAL DEFAULT 0,
    total_deductions REAL DEFAULT 0,
    net_pay REAL DEFAULT 0,
    snapshot_note TEXT,
    reset_batch_id INTEGER,
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
);

CREATE INDEX IF NOT EXISTS idx_snapshot_category ON payroll_snapshots(category);
CREATE INDEX IF NOT EXISTS idx_snapshot_cycle ON payroll_snapshots(cycle_id);

CREATE TABLE IF NOT EXISTS payroll_reset_batches (
    batch_id INTEGER PRIMARY KEY AUTOINCREMENT,
    cycle_id INTEGER NOT NULL,
    category TEXT NOT NULL,
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    note TEXT
);

CREATE INDEX IF NOT EXISTS idx_prb_category_time ON payroll_reset_batches(category, created_at);
