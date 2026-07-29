# Regional Government Payroll System

## Overview
Web-based payroll management system for 38 Woredas and Regional Offices.
Replaces Microsoft Access with a modern web application.

## Features
- Multi-level user roles (Super Admin, Regional Admin, Woreda Admin)
- Automatic payroll calculations (Income Tax, Pension, ANDP, etc.)
- Draft/Final payroll workflow
- Salary Difference & Backpay tracking
- Bank payment export (CSV)
- Payslip generation (English & Amharic)
- Employee management with active/inactive status

## Installation

1. Install Python 3.8+
2. Install requirements:
   ```
   pip install -r requirements.txt
   ```
3. Initialize database:
   ```
   python app.py
   ```
   Or visit: http://localhost:5000/init-db

4. Login with default credentials:
   - Username: admin
   - Password: admin123

## User Roles

### Super Admin
- Manage all users
- Grant fiscal year permissions
- Finalize/Revert payrolls
- View all data

### Regional Office Admin
- Manage own office employees
- Create Draft/Final payrolls
- Manage sectors

### Woreda Admin
- Manage own woreda employees
- Create Draft/Final payrolls
- Manage internal offices

## Payroll Calculations

### Income Tax (Ethiopian brackets)
- 0-2,000: 0%
- 2,001-4,000: 15% - 300
- 4,001-7,000: 20% - 500
- 7,001-10,000: 25% - 850
- 10,001-14,000: 30% - 1,350
- Above 14,000: 35% - 2,050

### Pension
- Regular employees: 7% (employee) + 11% (employer)
- Police: 25% (employee) + 40% (employer)

### Other Deductions
- Afar Development: 1%
- HIV: 1%
- Cost Sharing: 10%
- ANDP: Sliding scale (0.2% - 2%)

## File Structure
```
payroll_system/
├── app.py                 # Main application
├── requirements.txt       # Python dependencies
├── templates/            # HTML templates
│   ├── base.html
│   ├── login.html
│   ├── dashboard.html
│   ├── employees.html
│   ├── employee_form.html
│   ├── payroll_list.html
│   ├── payroll_form.html
│   ├── payslip.html
│   ├── salary_difference.html
│   ├── backpay.html
│   └── users.html
└── static/              # CSS/JS files
```

## Database
SQLite database (payroll.db) with tables:
- regions
- regional_offices
- woredas
- internal_offices
- sectors
- employees
- users
- fiscal_year_permissions
- payrolls
- salary_differences
- backpays

## Export Features
- Bank payment CSV export
- Filter by payment method (Bank/Cash)
- Filter by payroll status (Draft/Final)

## Security
- Password hashing (Werkzeug)
- Session-based authentication
- Role-based access control
- Fiscal year permission system
