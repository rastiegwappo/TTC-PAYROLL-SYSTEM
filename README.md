# TTC Payroll System (Flask + SQLite)

This project is a lightweight TTC Payroll system built with:
- Python Flask (backend)
- SQLite (database, PythonAnywhere-friendly)
- Bootstrap + JavaScript (frontend)

## Features
- Admin login and category-separated dashboards
- Teacher records with category, status, and shift assignment
- Payroll computation and live payslip preview
- Statement/payslip sheet export with 4 records per page
- Payroll reset snapshots and history filtering
- Optimized for small teams (1-4 concurrent users)
- **3 Payroll Categories**: PM Shift, Special Shift, Trainer and Leaders

## Optimizations (Latest)
- ✅ Removed redundant database queries in dashboard rendering
- ✅ Added database indices for faster queries (teachers category, payrolls cycle, history)
- ✅ Fixed debug mode default (disabled in production)
- ✅ Cleaned up unnecessary MySQL schema files
- ✅ Optimized batch query operations
- ✅ Improved database connection pooling with WAL mode

## Setup
1. Create virtual environment:
   - `python -m venv .venv`
   - `.venv\Scripts\activate`
2. Install dependencies:
   - `pip install -r requirements.txt`
3. Run locally:
   - `python app.py`

For PythonAnywhere, point WSGI to `wsgi.py` and set environment values as needed.

## Environment Variables
- `DB_PATH` (optional SQLite file path, defaults to `instance/payroll_system.db`)
- `FLASK_SECRET_KEY`
- `APP_HOST` (default `0.0.0.0`)
- `APP_PORT` (default `5000`)
- `FLASK_DEBUG` (default `0` - set to `1` for development only)
