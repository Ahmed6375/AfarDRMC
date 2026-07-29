from flask import Flask, render_template, request, redirect, url_for, flash
from flask_sqlalchemy import SQLAlchemy
from flask_login import LoginManager, login_user, logout_user, login_required, current_user
from werkzeug.security import generate_password_hash, check_password_hash
from functools import wraps
from datetime import datetime
from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import csv
import io

# ==================== APP CONFIGURATION ====================

app = Flask(__name__)
app.config['SECRET_KEY'] = 'your-secret-key-change-this'
app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///payroll.db'
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False

db = SQLAlchemy(app)
login_manager = LoginManager(app)
login_manager.login_view = 'login'

# ==================== ROLES ====================

ROLE_SUPER_ADMIN = 'super_admin'
ROLE_ADMIN = 'admin'
ROLE_OFFICE_ADMIN = 'office_admin'
ROLE_USER = 'user'

# ==================== CONTEXT PROCESSOR ====================

@app.context_processor
def inject_user():
    return dict(user=current_user)

# ==================== ETHIOPIAN TAX CALCULATION (2025 Rates) ====================

def calculate_income_tax(taxable_income):
    if taxable_income <= 2000:
        return 0
    elif taxable_income <= 4000:
        return taxable_income * 0.15 - 300
    elif taxable_income <= 7000:
        return taxable_income * 0.20 - 500
    elif taxable_income <= 10000:
        return taxable_income * 0.25 - 850
    elif taxable_income <= 14000:
        return taxable_income * 0.30 - 1350
    else:
        return taxable_income * 0.35 - 2050


def calculate_prosperity_party(net_salary1, is_voluntary=True):
    if net_salary1 is None:
        return 0
    try:
        net_salary1 = float(net_salary1)
    except (TypeError, ValueError):
        return 0

    if not is_voluntary:
        return 0

    if net_salary1 > 10000:
        return net_salary1 * 0.02
    elif net_salary1 >= 9001:
        return net_salary1 * 0.018
    elif net_salary1 >= 8001:
        return net_salary1 * 0.016
    elif net_salary1 >= 7001:
        return net_salary1 * 0.014
    elif net_salary1 >= 6001:
        return net_salary1 * 0.012
    elif net_salary1 >= 5001:
        return net_salary1 * 0.01
    else:
        return net_salary1 * 0.008

# ==================== DUPLICATE NATIONAL ID CHECK ====================

def is_national_id_duplicate(national_id, exclude_emp_id=None, exclude_family_id=None):
    """Check if a National ID (FUN) already exists. Returns True if duplicate."""
    if not national_id or not str(national_id).strip():
        return False  # Empty IDs are not checked
    
    national_id = str(national_id).strip()
    
    # Check in ProjectEmployee (heads)
    emp_query = ProjectEmployee.query.filter_by(national_id=national_id)
    if exclude_emp_id:
        emp_query = emp_query.filter(ProjectEmployee.id != exclude_emp_id)
    if emp_query.first():
        return True
    
    # Check in ProjectFamilyMember (family members)
    fam_query = ProjectFamilyMember.query.filter_by(national_id=national_id)
    if exclude_family_id:
        fam_query = fam_query.filter(ProjectFamilyMember.id != exclude_family_id)
    if fam_query.first():
        return True
    
    return False
# ==================== KEBELE MODEL ====================

class Kebele(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), nullable=False)
    code = db.Column(db.String(20), nullable=False, unique=True)
    woreda_id = db.Column(db.Integer, db.ForeignKey('woreda.id'), nullable=True)   # <-- ADDED
    created_at = db.Column(db.DateTime, default=db.func.current_timestamp())
    communities = db.relationship('Community', backref='kebele', lazy=True, cascade='all, delete-orphan')
    woreda = db.relationship('Woreda', backref='kebeles')                           # <-- ADDED

    def __repr__(self):
        return f'<Kebele {self.name}>'


# ==================== COMMUNITY MODEL (ጎጥ) ====================

class Community(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), nullable=False)
    code = db.Column(db.String(20), nullable=False, unique=True)
    kebele_id = db.Column(db.Integer, db.ForeignKey('kebele.id'), nullable=False)
    created_at = db.Column(db.DateTime, default=db.func.current_timestamp())
    employees = db.relationship('Employee', backref='community', lazy=True)

    def __repr__(self):
        return f'<Community {self.name}>'


# ==================== WOREDA MODEL ====================

class Woreda(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), nullable=False)
    code = db.Column(db.String(20), nullable=False, unique=True)
    created_at = db.Column(db.DateTime, default=db.func.current_timestamp())
    offices = db.relationship('Office', backref='woreda', lazy=True, cascade='all, delete-orphan')

    def __repr__(self):
        return f'<Woreda {self.name}>'


# ==================== OFFICE MODEL ====================

class Office(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), nullable=False)
    code = db.Column(db.String(20), nullable=False, unique=True)
    woreda_id = db.Column(db.Integer, db.ForeignKey('woreda.id'), nullable=True)
    is_regional = db.Column(db.Boolean, default=False)
    created_at = db.Column(db.DateTime, default=db.func.current_timestamp())
    departments = db.relationship('Department', backref='office', lazy=True, cascade='all, delete-orphan')
    employees = db.relationship('Employee', backref='office', lazy=True)

    def __repr__(self):
        return f'<Office {self.name}>'


# ==================== DEPARTMENT MODEL ====================

class Department(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), nullable=False)
    code = db.Column(db.String(20), nullable=False)
    office_id = db.Column(db.Integer, db.ForeignKey('office.id'), nullable=False)
    created_at = db.Column(db.DateTime, default=db.func.current_timestamp())
    employees = db.relationship('Employee', backref='department', lazy=True)

    def __repr__(self):
        return f'<Department {self.name}>'


# ==================== EMPLOYEE MODEL ====================

class Employee(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    emp_id = db.Column(db.String(20), unique=True, nullable=False)
    employee_name_a = db.Column(db.String(100), nullable=False)
    employee_name_am = db.Column(db.String(100), nullable=False)
    woreda_id = db.Column(db.Integer, db.ForeignKey('woreda.id'), nullable=True)
    office_id = db.Column(db.Integer, db.ForeignKey('office.id'), nullable=True)
    department_id = db.Column(db.Integer, db.ForeignKey('department.id'), nullable=True)
    kebele_id = db.Column(db.Integer, db.ForeignKey('kebele.id'), nullable=True)
    community_id = db.Column(db.Integer, db.ForeignKey('community.id'), nullable=True)
    position = db.Column(db.String(100), nullable=False)
    basic_salary = db.Column(db.Float, nullable=False, default=0)
    salary = db.Column(db.Float, nullable=False, default=0)
    account_number = db.Column(db.String(50), nullable=True)
    working_days = db.Column(db.Integer, default=30)
    taxable_all = db.Column(db.Float, default=0)
    non_taxable = db.Column(db.Float, default=0)
    other_allowance = db.Column(db.Float, default=0)
    desert_all_rate = db.Column(db.Float, default=0)
    afar_development = db.Column(db.Float, default=0)
    is_afar_voluntary = db.Column(db.Boolean, default=False)
    hiv = db.Column(db.Float, default=0)
    is_hiv_voluntary = db.Column(db.Boolean, default=False)
    cost_sharing = db.Column(db.Float, default=0)
    is_costsharing_voluntary = db.Column(db.Boolean, default=False)
    prosperity_party = db.Column(db.Float, default=0)
    is_voluntary = db.Column(db.Boolean, default=False)
    abay = db.Column(db.Float, default=0)
    loan = db.Column(db.Float, default=0)
    social = db.Column(db.Float, default=0)
    fines = db.Column(db.Float, default=0)
    others_deductible = db.Column(db.Float, default=0)
    pension = db.Column(db.Float, default=0)
    pension1 = db.Column(db.Float, default=0)
    income_tax = db.Column(db.Float, default=0)
    net_salary1 = db.Column(db.Float, default=0)
    net_salary = db.Column(db.Float, default=0)
    employment_type = db.Column(db.String(20), default='Permanent')
    is_office = db.Column(db.Boolean, default=False)
    is_police = db.Column(db.Boolean, default=False)
    is_temporary = db.Column(db.Boolean, default=False)
    grade = db.Column(db.String(20), nullable=True)
    email = db.Column(db.String(100), nullable=True)
    address = db.Column(db.String(200), nullable=True)
    status = db.Column(db.String(20), default='Active')
    created_at = db.Column(db.DateTime, default=db.func.current_timestamp())
    updated_at = db.Column(db.DateTime, default=db.func.current_timestamp(), onupdate=db.func.current_timestamp())

    def calculate_all(self):
        desert_allowance = (self.basic_salary * self.desert_all_rate) + self.other_allowance
        gross_salary = self.basic_salary + desert_allowance + self.taxable_all

        if self.is_police:
            self.pension = gross_salary * 0.40
            self.pension1 = gross_salary * 0.25
        elif not self.is_office and not self.is_temporary and self.working_days > 0:
            self.pension = gross_salary * 0.18
            self.pension1 = gross_salary * 0.07
        else:
            self.pension = 0
            self.pension1 = 0

        taxable_income = max(0, gross_salary - self.non_taxable)
        self.income_tax = calculate_income_tax(taxable_income)

        if self.is_afar_voluntary:
            self.afar_development = gross_salary * 0.01
        else:
            self.afar_development = 0

        if self.is_hiv_voluntary:
            self.hiv = gross_salary * 0.01
        else:
            self.hiv = 0

        if self.is_costsharing_voluntary:
            self.cost_sharing = gross_salary * 0.10
        else:
            self.cost_sharing = 0

        self.net_salary1 = gross_salary - (self.income_tax + self.pension1)
        if self.net_salary1 < 0:
            self.net_salary1 = 0

        self.prosperity_party = calculate_prosperity_party(self.net_salary1, self.is_voluntary)

        total_deductions = (
            self.income_tax + self.pension1 + self.afar_development +
            self.hiv + self.cost_sharing + self.prosperity_party +
            self.abay + self.loan + self.social + self.fines + self.others_deductible
        )

        self.net_salary = gross_salary - total_deductions
        self.salary = gross_salary
        return self.net_salary

    def full_name(self):
        return self.employee_name_a

    def __repr__(self):
        return f'<Employee {self.emp_id}>'
# ==================== PROJECT MODEL ====================

class Project(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), nullable=False)
    project_type = db.Column(db.String(20), nullable=False)  # 'IDP' or 'Relief'
    woreda_id = db.Column(db.Integer, db.ForeignKey('woreda.id'), nullable=False)
    created_at = db.Column(db.DateTime, default=db.func.current_timestamp())
    
    woreda = db.relationship('Woreda', backref='projects')
    
    def __repr__(self):
        return f'<Project {self.name}>'
# ==================== PROJECT EMPLOYEE MODEL (አዲስ) ====================

class ProjectEmployee(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    employee_id = db.Column(db.String(30), unique=True, nullable=True)
    full_name = db.Column(db.String(100), nullable=False)
    national_id = db.Column(db.String(50), nullable=True)
    sex = db.Column(db.String(10), nullable=False)
    age = db.Column(db.Integer, nullable=False)
    total_male = db.Column(db.Integer, default=0)
    total_female = db.Column(db.Integer, default=0)
    hh_total = db.Column(db.Integer, default=0)
    project_type = db.Column(db.String(20), default='IDP')
    project_id = db.Column(db.Integer, db.ForeignKey('project.id'), nullable=True)  # <-- nullable=True
    kebele_id = db.Column(db.Integer, db.ForeignKey('kebele.id'), nullable=True)
    community_id = db.Column(db.Integer, db.ForeignKey('community.id'), nullable=True)
    created_at = db.Column(db.DateTime, default=db.func.current_timestamp())

    project = db.relationship('Project', backref='project_employees')
    kebele = db.relationship('Kebele', backref='project_employees')
    community = db.relationship('Community', backref='project_employees')

    def __repr__(self):
        return f'<ProjectEmployee {self.employee_id}>'
class ProjectFamilyMember(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    family_id = db.Column(db.String(50), unique=True, nullable=False)
    project_employee_id = db.Column(db.Integer, db.ForeignKey('project_employee.id'), nullable=False)
    full_name = db.Column(db.String(100), nullable=False)
    national_id = db.Column(db.String(50), nullable=True)
    sex = db.Column(db.String(10), nullable=False)
    age = db.Column(db.Integer, nullable=False)
    relationship = db.Column(db.String(50), nullable=False)
    created_at = db.Column(db.DateTime, default=db.func.current_timestamp())

    project_employee = db.relationship('ProjectEmployee', backref='family_members')

    def __repr__(self):
        return f'<ProjectFamilyMember {self.family_id}>'

# ==================== BACKPAY MODEL ====================

class Backpay(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    request_id = db.Column(db.String(50), unique=True, nullable=False)
    employee_id = db.Column(db.Integer, db.ForeignKey('employee.id'), nullable=False)
    backpay_type = db.Column(db.String(50), nullable=False)
    period = db.Column(db.String(50), nullable=False)
    amount = db.Column(db.Float, nullable=False)
    reason = db.Column(db.Text, nullable=False)
    status = db.Column(db.String(20), default='Pending')
    requested_at = db.Column(db.DateTime, default=db.func.current_timestamp())
    approved_by = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=True)
    approved_at = db.Column(db.DateTime, nullable=True)
    employee = db.relationship('Employee', backref='backpays')
    approver = db.relationship('User', backref='approved_backpays')

    def __repr__(self):
        return f'<Backpay {self.request_id}>'


# ==================== SALARY DIFF MODEL ====================

class SalaryDiff(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    adjustment_id = db.Column(db.String(50), unique=True, nullable=False)
    employee_id = db.Column(db.Integer, db.ForeignKey('employee.id'), nullable=False)
    adjustment_type = db.Column(db.String(50), nullable=False)
    old_grade = db.Column(db.String(20), nullable=True)
    new_grade = db.Column(db.String(20), nullable=False)
    old_salary = db.Column(db.Float, nullable=True)
    new_salary = db.Column(db.Float, nullable=False)
    difference = db.Column(db.Float, nullable=False)
    effective_date = db.Column(db.Date, nullable=False)
    reason = db.Column(db.Text, nullable=False)
    status = db.Column(db.String(20), default='Pending')
    created_at = db.Column(db.DateTime, default=db.func.current_timestamp())
    employee = db.relationship('Employee', backref='salary_diffs')

    def __repr__(self):
        return f'<SalaryDiff {self.adjustment_id}>'


# ==================== PAYROLL MODEL ====================

class Payroll(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    office_id = db.Column(db.Integer, db.ForeignKey('office.id'), nullable=False)
    payroll_month = db.Column(db.Integer, nullable=False)
    payroll_year = db.Column(db.Integer, nullable=False)
    total_employees = db.Column(db.Integer, default=0)
    total_gross = db.Column(db.Float, default=0)
    total_deductions = db.Column(db.Float, default=0)
    total_net = db.Column(db.Float, default=0)
    payment_method = db.Column(db.String(20), default='bank')
    status = db.Column(db.String(20), default='draft')
    created_by = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=True)
    created_at = db.Column(db.DateTime, default=db.func.current_timestamp())
    finalized_at = db.Column(db.DateTime, nullable=True)
    finalized_by = db.Column(db.Integer, db.ForeignKey('user.id'), nullable=True)
    office = db.relationship('Office', backref='payrolls')
    creator = db.relationship('User', foreign_keys=[created_by], backref='created_payrolls')
    finalizer = db.relationship('User', foreign_keys=[finalized_by], backref='finalized_payrolls')

    def __repr__(self):
        return f'<Payroll {self.office.code} - {self.payroll_month}/{self.payroll_year}>'


# ==================== PAYROLL DETAIL MODEL ====================

class PayrollDetail(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    payroll_id = db.Column(db.Integer, db.ForeignKey('payroll.id'), nullable=False)
    employee_id = db.Column(db.Integer, db.ForeignKey('employee.id'), nullable=False)
    gross_salary = db.Column(db.Float, default=0)
    income_tax = db.Column(db.Float, default=0)
    pension1 = db.Column(db.Float, default=0)
    afar_development = db.Column(db.Float, default=0)
    hiv = db.Column(db.Float, default=0)
    cost_sharing = db.Column(db.Float, default=0)
    prosperity_party = db.Column(db.Float, default=0)
    abay = db.Column(db.Float, default=0)
    loan = db.Column(db.Float, default=0)
    social = db.Column(db.Float, default=0)
    fines = db.Column(db.Float, default=0)
    others_deductible = db.Column(db.Float, default=0)
    total_deductions = db.Column(db.Float, default=0)
    net_salary = db.Column(db.Float, default=0)
    payroll = db.relationship('Payroll', backref='details')
    employee = db.relationship('Employee', backref='payroll_details')

    def __repr__(self):
        return f'<PayrollDetail {self.employee.emp_id}>'


# ==================== USER MODEL ====================

class User(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    username = db.Column(db.String(80), unique=True, nullable=False)
    full_name = db.Column(db.String(120), nullable=False)
    password_hash = db.Column(db.String(200), nullable=False)
    role = db.Column(db.String(50), default='user')
    location_type = db.Column(db.String(50), nullable=True)
    location_id = db.Column(db.Integer, nullable=True)

    def is_authenticated(self):
        return True

    def is_active(self):
        return True

    def is_anonymous(self):
        return False

    def get_id(self):
        return str(self.id)

    def check_password(self, password):
        return check_password_hash(self.password_hash, password)

    def get_location_name(self):
        if self.location_type == 'woreda' and self.location_id:
            woreda = Woreda.query.get(self.location_id)
            return woreda.name if woreda else 'Unknown'
        elif self.location_type == 'office' and self.location_id:
            office = Office.query.get(self.location_id)
            return office.name if office else 'Unknown'
        elif self.location_type == 'department' and self.location_id:
            dept = Department.query.get(self.location_id)
            return dept.name if dept else 'Unknown'
        return None


# ==================== LOGIN MANAGER ====================

@login_manager.user_loader
def load_user(user_id):
    return User.query.get(int(user_id))


# ==================== ROLE REQUIRED DECORATOR ====================

def role_required(allowed_roles):
    def decorator(f):
        @wraps(f)
        def decorated_function(*args, **kwargs):
            if not current_user.is_authenticated:
                return redirect(url_for('login'))
            if current_user.role not in allowed_roles:
                flash('You do not have permission to access this page.', 'danger')
                return redirect(url_for('dashboard'))
            return f(*args, **kwargs)
        return decorated_function
    return decorator


# ==================== HELPER FUNCTIONS ====================

def get_woreda_offices(woreda_id):
    return Office.query.filter_by(woreda_id=woreda_id).all()

def get_woreda_employees(woreda_id):
    offices = get_woreda_offices(woreda_id)
    office_ids = [o.id for o in offices]
    if office_ids:
        return Employee.query.filter(Employee.office_id.in_(office_ids)).all()
    return []

def get_woreda_stats(woreda_id):
    employees = get_woreda_employees(woreda_id)
    offices = get_woreda_offices(woreda_id)
    office_ids = [o.id for o in offices]
    pending_backpay = 0
    if office_ids:
        emp_ids = [e.id for e in Employee.query.filter(Employee.office_id.in_(office_ids)).all()]
        if emp_ids:
            pending_backpay = Backpay.query.filter(
                Backpay.employee_id.in_(emp_ids),
                Backpay.status == 'Pending'
            ).count()
    total_payroll = sum(e.basic_salary for e in employees) if employees else 0
    total_net = sum(e.net_salary for e in employees) if employees else 0
    return {
        'total_employees': len(employees),
        'total_offices': len(offices),
        'pending_backpay': pending_backpay,
        'monthly_payroll': total_payroll,
        'monthly_net': total_net
    }


# ==================== DEFAULT DATA FUNCTIONS ====================

def create_default_admin():
    with app.app_context():
        admin = User.query.filter_by(username='admin').first()
        if not admin:
            admin_user = User(
                username='admin',
                full_name='Administrator',
                password_hash=generate_password_hash('admin123'),
                role=ROLE_SUPER_ADMIN
            )
            db.session.add(admin_user)
            db.session.commit()
            print("✅ Default admin created: admin / admin123")


def create_default_locations():
    with app.app_context():
        if Woreda.query.count() == 0:
            woredas = ['Mareka', 'Dubti', 'Woreda 3', 'Woreda 4', 'Woreda 5']
            for i, w_name in enumerate(woredas, 1):
                db.session.add(Woreda(name=w_name, code=f'W{i:02d}'))
            db.session.commit()
            print("✅ Default Woredas created")

        if Office.query.filter_by(is_regional=True).count() == 0:
            regional_offices = ['Finance Office', 'HR Office', 'IT Office']
            for i, o_name in enumerate(regional_offices, 1):
                db.session.add(Office(name=o_name, code=f'R-O{i:02d}', is_regional=True))
            db.session.commit()
            print("✅ Default Regional Offices created")


def create_default_kebeles():
    with app.app_context():
        if Kebele.query.count() == 0:
            kebeles = ['ቀበሌ 01', 'ቀበሌ 02', 'ቀበሌ 03']
            for i, k_name in enumerate(kebeles, 1):
                db.session.add(Kebele(name=k_name, code=f'K{i:02d}'))
            db.session.commit()
            print("✅ Default Kebeles created")

        if Community.query.count() == 0:
            kebele = Kebele.query.filter_by(code='K01').first()
            if kebele:
                communities = ['ጎጥ 01', 'ጎጥ 02']
                for i, c_name in enumerate(communities, 1):
                    db.session.add(Community(name=c_name, code=f'K01-G{i:02d}', kebele_id=kebele.id))
                db.session.commit()
                print("✅ Default Communities created")


def create_sample_employees():
    with app.app_context():
        if Employee.query.count() == 0:
            woreda = Woreda.query.filter_by(code='W01').first()
            if not woreda:
                woreda = Woreda(name='Mareka', code='W01')
                db.session.add(woreda)
                db.session.commit()

            offices_data = [
                ('Woreda Admin', 'W01-O01'),
                ('Health Center', 'W01-O02'),
                ('Education Office', 'W01-O03'),
                ('Agriculture Office', 'W01-O04'),
            ]
            offices = []
            for name, code in offices_data:
                office = Office.query.filter_by(code=code).first()
                if not office:
                    office = Office(name=name, code=code, woreda_id=woreda.id)
                    db.session.add(office)
                    db.session.commit()
                offices.append(office)

            if len(offices) < 4:
                print("⚠️ Could not create all offices, skipping employees")
                return

            employees_data = [
                ('MWR-001', 'Abebe Bikila Kebede', 'አበበ ቢቂላ ከበደ', offices[1].id, woreda.id, 'Head Nurse', 15000, 'Grade 10', '1234567890'),
                ('MWR-002', 'Fatuma Tadesse Bekele', 'ፋጡማ ታደሰ በቀለ', offices[2].id, woreda.id, 'School Principal', 18000, 'Grade 12', '1234567891'),
                ('MWR-003', 'Dawit Kebede Alemu', 'ዳዊት ከበደ አለሙ', offices[3].id, woreda.id, 'Extension Officer', 12000, 'Grade 8', '1234567892'),
                ('MWR-004', 'Tigist Haile Girma', 'ትግስት ሀይሌ ግርማ', offices[0].id, woreda.id, 'Finance Officer', 14000, 'Grade 9', '1234567893'),
                ('MWR-005', 'Mulugeta Alemu Tadesse', 'ሙሉጌታ አለሙ ታደሰ', offices[0].id, woreda.id, 'Legal Officer', 17000, 'Grade 11', '1234567894'),
                ('MWR-006', 'Hanna Girma Bekele', 'ሀና ግርማ በቀለ', offices[1].id, woreda.id, 'Midwife', 13500, 'Grade 9', '1234567895'),
            ]

            for emp_id, name_en, name_am, off_id, w_id, pos, basic_sal, grade, acc in employees_data:
                existing = Employee.query.filter_by(emp_id=emp_id).first()
                if not existing:
                    emp = Employee(
                        emp_id=emp_id,
                        employee_name_a=name_en,
                        employee_name_am=name_am,
                        office_id=off_id,
                        woreda_id=w_id,
                        position=pos,
                        grade=grade,
                        basic_salary=basic_sal,
                        salary=basic_sal,
                        account_number=acc,
                        working_days=30,
                        employment_type='Permanent',
                        status='Active',
                        desert_all_rate=0,
                        taxable_all=0,
                        non_taxable=0,
                        other_allowance=0,
                        afar_development=0,
                        hiv=0,
                        cost_sharing=0,
                        prosperity_party=0,
                        abay=0,
                        loan=0,
                        social=0,
                        fines=0,
                        others_deductible=0,
                        pension=0,
                        pension1=0,
                        income_tax=0,
                        net_salary1=0,
                        net_salary=0
                    )
                    emp.calculate_all()
                    db.session.add(emp)
                    db.session.commit()

            print("✅ Sample employees created")


def create_sample_backpay():
    with app.app_context():
        if Backpay.query.count() == 0:
            employees = Employee.query.limit(3).all()
            if len(employees) < 3:
                print("⚠️ Not enough employees for sample backpay, skipping")
                return
            backpay_data = [
                ('BKP-2026-089', employees[0].id, 'Salary Arrears', 'June 2026', 3200, 'Missed promotion increment'),
                ('BKP-2026-090', employees[1].id, 'Grade Adjustment', 'Ongoing', 450, 'Grade 7 to Grade 8 promotion'),
                ('BKP-2026-091', employees[2].id, 'Missed Payment', 'May-Jun 2026', 6800, 'System error caused missed pay'),
            ]
            for req_id, emp_id, btype, period, amount, reason in backpay_data:
                existing = Backpay.query.filter_by(request_id=req_id).first()
                if not existing:
                    bp = Backpay(
                        request_id=req_id,
                        employee_id=emp_id,
                        backpay_type=btype,
                        period=period,
                        amount=amount,
                        reason=reason,
                        status='Pending'
                    )
                    db.session.add(bp)
            db.session.commit()
            print("✅ Sample backpay requests created")


def create_sample_salary_diffs():
    with app.app_context():
        if SalaryDiff.query.count() == 0:
            employees = Employee.query.all()
            if len(employees) < 3:
                print(f"⚠️ Only {len(employees)} employees found, need 3 for sample salary diffs")
                if len(employees) >= 1:
                    diffs_data = [
                        ('SAD-2026-023', employees[0].id, 'Promotion', 'Grade 11', 'Grade 12', 19500, 22000, 2500, '2026-08-01', 'Pending'),
                    ]
                else:
                    print("⚠️ No employees found, skipping salary diffs")
                    return
            else:
                diffs_data = [
                    ('SAD-2026-023', employees[1].id, 'Promotion', 'Grade 11', 'Grade 12', 19500, 22000, 2500, '2026-08-01', 'Pending'),
                    ('SAD-2026-020', employees[0].id, 'Grade Change', 'Grade 10', 'Grade 11', 18500, 20500, 2000, '2026-07-01', 'Applied'),
                    ('SAD-2026-015', employees[2].id, 'Correction', 'Grade 8', 'Grade 9', 15200, 16800, 1600, '2026-06-01', 'Applied'),
                ]

            for adj_id, emp_id, adj_type, old_g, new_g, old_s, new_s, diff, eff_date, status in diffs_data:
                existing = SalaryDiff.query.filter_by(adjustment_id=adj_id).first()
                if not existing:
                    sd = SalaryDiff(
                        adjustment_id=adj_id,
                        employee_id=emp_id,
                        adjustment_type=adj_type,
                        old_grade=old_g,
                        new_grade=new_g,
                        old_salary=old_s,
                        new_salary=new_s,
                        difference=diff,
                        effective_date=eff_date,
                        reason=f'{adj_type} adjustment approved',
                        status=status
                    )
                    db.session.add(sd)
            db.session.commit()
            print("✅ Sample salary diffs created")


# ==================== ROUTES ====================

@app.route('/')
def index():
    return redirect(url_for('login'))


@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        username = request.form.get('username')
        password = request.form.get('password')
        user = User.query.filter_by(username=username).first()

        if user and user.check_password(password):
            login_user(user)
            flash(f'Welcome, {user.full_name}!', 'success')
            return redirect(url_for('dashboard'))
        else:
            flash('Invalid username or password', 'danger')

    return render_template('login.html')


@app.route('/logout')
@login_required
def logout():
    logout_user()
    flash('You have been logged out.', 'success')
    return redirect(url_for('login'))


# ==================== DASHBOARD ====================

@app.route('/dashboard')
@login_required
def dashboard():
    if current_user.role == ROLE_SUPER_ADMIN:
        stats = {
            'total_woredas': Woreda.query.count(),
            'total_offices': Office.query.count(),
            'total_departments': Department.query.count(),
            'total_users': User.query.count(),
            'total_employees': Employee.query.count(),
        }
        return render_template('dashboard.html', stats=stats, role='super_admin')

    elif current_user.role == ROLE_ADMIN:
        if current_user.location_type == 'woreda' and current_user.location_id:
            stats = get_woreda_stats(current_user.location_id)
            woreda = Woreda.query.get(current_user.location_id)
            employees = get_woreda_employees(current_user.location_id)
            offices = get_woreda_offices(current_user.location_id)

            office_ids = [o.id for o in offices]
            pending_backpays = []
            if office_ids:
                emp_ids = [e.id for e in Employee.query.filter(Employee.office_id.in_(office_ids)).all()]
                if emp_ids:
                    pending_backpays = Backpay.query.filter(
                        Backpay.employee_id.in_(emp_ids),
                        Backpay.status == 'Pending'
                    ).all()

            return render_template('dashboard.html',
                                 stats=stats,
                                 woreda=woreda,
                                 employees=employees,
                                 offices=offices,
                                 pending_backpays=pending_backpays,
                                 role='woreda_admin',
                                 current_month=datetime.now().strftime('%B %Y'))
        else:
            stats = {
                'total_employees': 0,
                'total_offices': 0,
                'pending_backpay': 0,
                'monthly_payroll': 0,
                'monthly_net': 0
            }
            flash('Woreda admin account is not assigned to a woreda.', 'warning')
            return render_template('dashboard.html', stats=stats, role='woreda_admin',
                                 current_month=datetime.now().strftime('%B %Y'))

    else:
        stats = {
            'total_employees': 0,
            'total_offices': 0,
            'pending_backpay': 0,
            'monthly_payroll': 0,
            'monthly_net': 0
        }
        return render_template('dashboard.html', stats=stats, role='user',
                             current_month=datetime.now().strftime('%B %Y'))


# ==================== EMPLOYEES ====================

@app.route('/employees')
@login_required
def employees():
    if current_user.role == ROLE_SUPER_ADMIN:
        all_employees = Employee.query.all()
        all_offices = Office.query.all()
        all_woredas = Woreda.query.all()
        all_kebeles = Kebele.query.all()
        all_communities = Community.query.all()
    elif current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        all_employees = get_woreda_employees(current_user.location_id)
        all_offices = get_woreda_offices(current_user.location_id)
        all_woredas = [Woreda.query.get(current_user.location_id)]
        all_kebeles = Kebele.query.filter_by(woreda_id=current_user.location_id).all()
        kebele_ids = [k.id for k in all_kebeles]
        all_communities = Community.query.filter(Community.kebele_id.in_(kebele_ids)).all() if kebele_ids else []
    else:
        all_employees = Employee.query.limit(50).all()
        all_offices = Office.query.all()
        all_woredas = Woreda.query.all()
        all_kebeles = Kebele.query.all()
        all_communities = Community.query.all()

    return render_template('employees.html', employees=all_employees, offices=all_offices, woredas=all_woredas, kebeles=all_kebeles, communities=all_communities)

@app.route('/employee/add', methods=['POST'])
@login_required
def add_employee():
    emp_id = request.form.get('emp_id')
    employee_name_a = request.form.get('employee_name_a')
    employee_name_am = request.form.get('employee_name_am')
    woreda_id = request.form.get('woreda_id', type=int)
    office_id = request.form.get('office_id', type=int)
    kebele_id = request.form.get('kebele_id', type=int)
    community_id = request.form.get('community_id', type=int)
    position = request.form.get('position')
    basic_salary = float(request.form.get('basic_salary', 0))
    account_number = request.form.get('account_number')
    working_days = int(request.form.get('working_days', 30))
    grade = request.form.get('grade')
    employment_type = request.form.get('employment_type', 'Permanent')

    is_office = request.form.get('is_office') == 'on'
    is_police = request.form.get('is_police') == 'on'
    is_temporary = request.form.get('is_temporary') == 'on'

    taxable_all = float(request.form.get('taxable_all', 0))
    non_taxable = float(request.form.get('non_taxable', 0))
    other_allowance = float(request.form.get('other_allowance', 0))
    desert_all_rate = float(request.form.get('desert_all_rate', 0))

    is_voluntary = request.form.get('is_voluntary') == 'on'
    is_afar_voluntary = request.form.get('is_afar_voluntary') == 'on'
    is_hiv_voluntary = request.form.get('is_hiv_voluntary') == 'on'
    is_costsharing_voluntary = request.form.get('is_costsharing_voluntary') == 'on'

    afar_development = float(request.form.get('afar_development', 0))
    hiv = float(request.form.get('hiv', 0))
    cost_sharing = float(request.form.get('cost_sharing', 0))
    abay = float(request.form.get('abay', 0))
    loan = float(request.form.get('loan', 0))
    social = float(request.form.get('social', 0))
    fines = float(request.form.get('fines', 0))
    others_deductible = float(request.form.get('others_deductible', 0))

    if current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        if office_id:
            office = Office.query.get(office_id)
            if not office or office.woreda_id != current_user.location_id:
                flash('You can only add employees to your own woreda offices.', 'danger')
                return redirect(url_for('employees'))
        woreda_id = current_user.location_id

    new_employee = Employee(
        emp_id=emp_id,
        employee_name_a=employee_name_a,
        employee_name_am=employee_name_am,
        woreda_id=woreda_id,
        office_id=office_id,
        kebele_id=kebele_id,
        community_id=community_id,
        position=position,
        basic_salary=basic_salary,
        account_number=account_number,
        working_days=working_days,
        grade=grade,
        employment_type=employment_type,
        taxable_all=taxable_all,
        non_taxable=non_taxable,
        other_allowance=other_allowance,
        desert_all_rate=desert_all_rate,
        afar_development=afar_development,
        hiv=hiv,
        cost_sharing=cost_sharing,
        abay=abay,
        loan=loan,
        social=social,
        fines=fines,
        others_deductible=others_deductible,
        is_office=is_office,
        is_police=is_police,
        is_temporary=is_temporary,
        is_voluntary=is_voluntary,
        is_afar_voluntary=is_afar_voluntary,
        is_hiv_voluntary=is_hiv_voluntary,
        is_costsharing_voluntary=is_costsharing_voluntary,
        status='Active'
    )

    new_employee.calculate_all()
    db.session.add(new_employee)
    db.session.commit()
    flash(f'Employee {employee_name_a} added successfully! Net Salary: {new_employee.net_salary:.2f} ETB', 'success')
    return redirect(url_for('employees'))


@app.route('/employee/edit/<int:employee_id>', methods=['POST'])
@login_required
def edit_employee(employee_id):
    emp = Employee.query.get_or_404(employee_id)

    if current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        office = Office.query.get(emp.office_id)
        if not office or office.woreda_id != current_user.location_id:
            flash('You can only edit employees in your own woreda.', 'danger')
            return redirect(url_for('employees'))

    emp.employee_name_a = request.form.get('employee_name_a', emp.employee_name_a)
    emp.employee_name_am = request.form.get('employee_name_am', emp.employee_name_am)
    emp.position = request.form.get('position', emp.position)
    emp.basic_salary = float(request.form.get('basic_salary', emp.basic_salary))
    emp.account_number = request.form.get('account_number', emp.account_number)
    emp.working_days = int(request.form.get('working_days', emp.working_days))
    emp.grade = request.form.get('grade', emp.grade)
    emp.employment_type = request.form.get('employment_type', emp.employment_type)

    emp.is_office = request.form.get('is_office') == 'on'
    emp.is_police = request.form.get('is_police') == 'on'
    emp.is_temporary = request.form.get('is_temporary') == 'on'

    emp.taxable_all = float(request.form.get('taxable_all', emp.taxable_all))
    emp.non_taxable = float(request.form.get('non_taxable', emp.non_taxable))
    emp.other_allowance = float(request.form.get('other_allowance', emp.other_allowance))
    emp.desert_all_rate = float(request.form.get('desert_all_rate', emp.desert_all_rate))

    emp.is_voluntary = request.form.get('is_voluntary') == 'on'
    emp.is_afar_voluntary = request.form.get('is_afar_voluntary') == 'on'
    emp.is_hiv_voluntary = request.form.get('is_hiv_voluntary') == 'on'
    emp.is_costsharing_voluntary = request.form.get('is_costsharing_voluntary') == 'on'

    emp.afar_development = float(request.form.get('afar_development', emp.afar_development))
    emp.hiv = float(request.form.get('hiv', emp.hiv))
    emp.cost_sharing = float(request.form.get('cost_sharing', emp.cost_sharing))
    emp.abay = float(request.form.get('abay', emp.abay))
    emp.loan = float(request.form.get('loan', emp.loan))
    emp.social = float(request.form.get('social', emp.social))
    emp.fines = float(request.form.get('fines', emp.fines))
    emp.others_deductible = float(request.form.get('others_deductible', emp.others_deductible))

    emp.calculate_all()
    db.session.commit()
    flash(f'Employee {emp.employee_name_a} updated successfully! Net Salary: {emp.net_salary:.2f} ETB', 'success')
    return redirect(url_for('employees'))


@app.route('/employee/delete/<int:employee_id>')
@login_required
def delete_employee(employee_id):
    emp = Employee.query.get_or_404(employee_id)

    if current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        office = Office.query.get(emp.office_id)
        if not office or office.woreda_id != current_user.location_id:
            flash('You can only delete employees in your own woreda.', 'danger')
            return redirect(url_for('employees'))

    db.session.delete(emp)
    db.session.commit()
    flash(f'Employee {emp.employee_name_a} deleted!', 'success')
    return redirect(url_for('employees'))

# ==================== PROJECT ROUTES ====================

@app.route('/projects')
@login_required
@role_required([ROLE_SUPER_ADMIN, ROLE_ADMIN])
def projects():
    if current_user.role == ROLE_SUPER_ADMIN:
        all_projects = Project.query.order_by(Project.created_at.desc()).all()
        all_woredas = Woreda.query.all()
    elif current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        all_projects = Project.query.filter_by(woreda_id=current_user.location_id).order_by(Project.created_at.desc()).all()
        all_woredas = [Woreda.query.get(current_user.location_id)] if current_user.location_id else []
    else:
        all_projects = []
        all_woredas = []
    return render_template('projects.html', projects=all_projects, woredas=all_woredas)


@app.route('/project/add', methods=['POST'])
@login_required
@role_required([ROLE_SUPER_ADMIN, ROLE_ADMIN])
def add_project():
    name = request.form.get('name')
    project_type = request.form.get('project_type')
    woreda_id = request.form.get('woreda_id', type=int)
    
    if current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        woreda_id = current_user.location_id
    
    new_project = Project(name=name, project_type=project_type, woreda_id=woreda_id)
    db.session.add(new_project)
    db.session.commit()
    flash(f'Project "{name}" registered successfully!', 'success')
    return redirect(url_for('projects'))


@app.route('/project/edit/<int:project_id>', methods=['POST'])
@login_required
@role_required([ROLE_SUPER_ADMIN, ROLE_ADMIN])
def edit_project(project_id):
    project = Project.query.get_or_404(project_id)
    
    if current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        if project.woreda_id != current_user.location_id:
            flash('You can only edit projects in your own woreda.', 'danger')
            return redirect(url_for('projects'))
    
    project.name = request.form.get('name', project.name)
    project.project_type = request.form.get('project_type', project.project_type)
    db.session.commit()
    flash('Project updated successfully!', 'success')
    return redirect(url_for('projects'))


@app.route('/project/delete/<int:project_id>')
@login_required
@role_required([ROLE_SUPER_ADMIN, ROLE_ADMIN])
def delete_project(project_id):
    project = Project.query.get_or_404(project_id)
    
    if current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        if project.woreda_id != current_user.location_id:
            flash('You can only delete projects in your own woreda.', 'danger')
            return redirect(url_for('projects'))
    
    db.session.delete(project)
    db.session.commit()
    flash(f'Project "{project.name}" deleted!', 'success')
    return redirect(url_for('projects'))
# ==================== PROJECT EMPLOYEE ROUTES (አዲስ) ====================

@app.route('/project-employees')
@login_required
def project_employees():
    kebele_id = request.args.get('kebele_id', type=int)
    community_id = request.args.get('community_id', type=int)

    query = ProjectEmployee.query

    # Woreda admin: only see employees in kebeles belonging to his woreda
    if current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        woreda_kebeles = Kebele.query.filter_by(woreda_id=current_user.location_id).all()
        woreda_kebele_ids = [k.id for k in woreda_kebeles]
        if woreda_kebele_ids:
            query = query.filter(ProjectEmployee.kebele_id.in_(woreda_kebele_ids))
        else:
            query = query.filter(False)

    if kebele_id:
        query = query.filter_by(kebele_id=kebele_id)
    if community_id:
        query = query.filter_by(community_id=community_id)

    employees = query.order_by(ProjectEmployee.created_at.desc()).all()

    # Filter dropdowns by woreda for woreda admin
    if current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        kebeles = Kebele.query.filter_by(woreda_id=current_user.location_id).all()
        kebele_ids = [k.id for k in kebeles]
        communities = Community.query.filter(Community.kebele_id.in_(kebele_ids)).all() if kebele_ids else []
    else:
        kebeles = Kebele.query.all()
        communities = Community.query.all()

    return render_template('project_employees.html',
                           employees=employees,
                           kebeles=kebeles,
                           communities=communities,
                           filter_kebele_id=kebele_id,
                           filter_community_id=community_id)
@app.route('/project-report')
@login_required
def project_report():
    kebele_id = request.args.get('kebele_id', type=int)
    project_type = request.args.get('project_type', '')

    # Base query + kebele list based on role
    if current_user.role == ROLE_SUPER_ADMIN:
        query = ProjectEmployee.query
        all_kebeles = Kebele.query.order_by(Kebele.name).all()
    elif current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        woreda_kebeles = Kebele.query.filter_by(woreda_id=current_user.location_id).order_by(Kebele.name).all()
        woreda_kebele_ids = [k.id for k in woreda_kebeles]
        query = ProjectEmployee.query.filter(ProjectEmployee.kebele_id.in_(woreda_kebele_ids))
        all_kebeles = woreda_kebeles
    else:
        query = ProjectEmployee.query
        all_kebeles = Kebele.query.order_by(Kebele.name).all()

    # Apply filters
    if kebele_id:
        query = query.filter_by(kebele_id=kebele_id)
    if project_type:
        query = query.filter_by(project_type=project_type)

    employees = query.all()

    # Group by Kebele + Community + Project Type (so IDP and Relief appear separately)
    from collections import defaultdict
    grouped = defaultdict(lambda: {
        'kebele': '',
        'community': '',
        'project_type': '',
        'male_headed': 0,
        'female_headed': 0,
        'male_members': 0,
        'female_members': 0
    })

    for emp in employees:
        key = (emp.kebele_id, emp.community_id, emp.project_type)
        grouped[key]['kebele'] = emp.kebele.name if emp.kebele else '-'
        grouped[key]['community'] = emp.community.name if emp.community else '-'
        grouped[key]['project_type'] = emp.project_type
        if emp.sex == 'Male':
            grouped[key]['male_headed'] += 1
        else:
            grouped[key]['female_headed'] += 1
        grouped[key]['male_members'] += emp.total_male
        grouped[key]['female_members'] += emp.total_female

    # Sort: Kebele name → Community name → Project type
    sorted_keys = sorted(grouped.keys(), key=lambda k: (
        grouped[k]['kebele'],
        grouped[k]['community'],
        grouped[k]['project_type']
    ))

    # Build rows with kebele subtotals
    report_rows = []
    current_kebele = None
    kebele_subtotal = {
        'male_headed': 0, 'female_headed': 0,
        'male_members': 0, 'female_members': 0
    }

    for key in sorted_keys:
        data = grouped[key]

        if current_kebele != data['kebele']:
            # Insert previous kebele total row
            if current_kebele is not None:
                report_rows.append({
                    'is_total': True,
                    'kebele': current_kebele,
                    'male_headed': kebele_subtotal['male_headed'],
                    'female_headed': kebele_subtotal['female_headed'],
                    'male_members': kebele_subtotal['male_members'],
                    'female_members': kebele_subtotal['female_members']
                })
            # Reset for new kebele
            current_kebele = data['kebele']
            kebele_subtotal = {
                'male_headed': 0, 'female_headed': 0,
                'male_members': 0, 'female_members': 0
            }

        report_rows.append({
            'is_total': False,
            'kebele': data['kebele'],
            'community': data['community'],
            'project_type': data['project_type'],
            'male_headed': data['male_headed'],
            'female_headed': data['female_headed'],
            'male_members': data['male_members'],
            'female_members': data['female_members']
        })

        kebele_subtotal['male_headed'] += data['male_headed']
        kebele_subtotal['female_headed'] += data['female_headed']
        kebele_subtotal['male_members'] += data['male_members']
        kebele_subtotal['female_members'] += data['female_members']

    # Add final kebele total
    if current_kebele is not None:
        report_rows.append({
            'is_total': True,
            'kebele': current_kebele,
            'male_headed': kebele_subtotal['male_headed'],
            'female_headed': kebele_subtotal['female_headed'],
            'male_members': kebele_subtotal['male_members'],
            'female_members': kebele_subtotal['female_members']
        })

    # Grand total = sum of all kebele totals
    grand_total = {
        'male_headed': sum(r['male_headed'] for r in report_rows if r['is_total']),
        'female_headed': sum(r['female_headed'] for r in report_rows if r['is_total']),
        'male_members': sum(r['male_members'] for r in report_rows if r['is_total']),
        'female_members': sum(r['female_members'] for r in report_rows if r['is_total'])
    }

    return render_template('project_report.html',
                           report_rows=report_rows,
                           grand_total=grand_total,
                           all_kebeles=all_kebeles,
                           filter_kebele_id=kebele_id,
                           filter_project_type=project_type)

@app.route('/beneficiary-reports')
@login_required
def beneficiary_reports_list():
    kebele_id = request.args.get('kebele_id', type=int)
    project_type = request.args.get('project_type', '')

    # Base query + kebele list based on role
    if current_user.role == ROLE_SUPER_ADMIN:
        query = ProjectEmployee.query
        all_kebeles = Kebele.query.order_by(Kebele.name).all()
    elif current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        woreda_kebeles = Kebele.query.filter_by(woreda_id=current_user.location_id).order_by(Kebele.name).all()
        woreda_kebele_ids = [k.id for k in woreda_kebeles]
        query = ProjectEmployee.query.filter(ProjectEmployee.kebele_id.in_(woreda_kebele_ids))
        all_kebeles = woreda_kebeles
    else:
        query = ProjectEmployee.query
        all_kebeles = Kebele.query.order_by(Kebele.name).all()

    # Apply filters
    if kebele_id:
        query = query.filter_by(kebele_id=kebele_id)
    if project_type:
        query = query.filter_by(project_type=project_type)

    employees = query.order_by(ProjectEmployee.created_at.desc()).all()

    return render_template('beneficiary_reports_list.html',
                           employees=employees,
                           all_kebeles=all_kebeles,
                           filter_kebele_id=kebele_id,
                           filter_project_type=project_type)


@app.route('/project-employee/<int:employee_id>/beneficiary-report')
@login_required
def beneficiary_report(employee_id):
    emp = ProjectEmployee.query.get_or_404(employee_id)

    if current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        kebele = Kebele.query.get(emp.kebele_id)
        if not kebele or kebele.woreda_id != current_user.location_id:
            flash('You can only view reports for your own woreda.', 'danger')
            return redirect(url_for('project_employees'))

    # Build beneficiary list: Employee as HEAD first, then family members
    beneficiaries = []

    # HH Head (the employee)
    beneficiaries.append({
        'id': f"{emp.employee_id}-1",
        'full_name': emp.full_name,
        'sex': emp.sex,
        'national_id': emp.national_id or '-',
        'age': emp.age,
        'relation': 'HEAD',
        'reg_date': emp.created_at.strftime('%d/%m/%Y') if emp.created_at else '-'
    })

    # Family members
    for idx, fm in enumerate(emp.family_members, start=2):
        beneficiaries.append({
            'id': f"{emp.employee_id}-{idx}",
            'full_name': fm.full_name,
            'sex': fm.sex,
            'national_id': fm.national_id or '-',
            'age': fm.age,
            'relation': fm.relationship.upper(),
            'reg_date': fm.created_at.strftime('%d/%m/%Y') if fm.created_at else '-'
        })

    # Program name mapping
    program_name = {
        'IDP': 'IDP Support',
        'Relief': 'Relief Support'
    }.get(emp.project_type, emp.project_type)

    return render_template('beneficiary_report.html',
                         employee=emp,
                         beneficiaries=beneficiaries,
                         program_name=program_name,
                         generated_at=datetime.now().strftime('%d/%m/%Y'))


@app.route('/beneficiary-reports/export')
@login_required
def export_beneficiary_excel():
    kebele_id = request.args.get('kebele_id', type=int) if request.args.get('kebele_id') else None
    project_type = request.args.get('project_type', '')

    if current_user.role == ROLE_SUPER_ADMIN:
        query = ProjectEmployee.query
    elif current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        woreda_kebeles = Kebele.query.filter_by(woreda_id=current_user.location_id).all()
        woreda_kebele_ids = [k.id for k in woreda_kebeles]
        query = ProjectEmployee.query.filter(ProjectEmployee.kebele_id.in_(woreda_kebele_ids))
    else:
        query = ProjectEmployee.query

    if kebele_id:
        query = query.filter_by(kebele_id=kebele_id)
    if project_type:
        query = query.filter_by(project_type=project_type)

    employees = query.order_by(ProjectEmployee.created_at.desc()).all()

    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow([
        "Employee ID", "Program Type", "Head Name", "Kebele", "Community",
        "Member Type", "Member ID", "Member Name", "Sex", "National ID (FUN)", "Age", "Relationship"
    ])

    for emp in employees:
        writer.writerow([
            emp.employee_id, emp.project_type, emp.full_name,
            emp.kebele.name if emp.kebele else "-",
            emp.community.name if emp.community else "-",
            "HEAD", f"{emp.employee_id}-1", emp.full_name,
            emp.sex, emp.national_id or "-", emp.age, "HEAD"
        ])
        for fm in emp.family_members:
            writer.writerow([
                emp.employee_id, emp.project_type, emp.full_name,
                emp.kebele.name if emp.kebele else "-",
                emp.community.name if emp.community else "-",
                "FAMILY", fm.family_id, fm.full_name,
                fm.sex, fm.national_id or "-", fm.age, fm.relationship
            ])

    output.seek(0)
    return output.getvalue(), 200, {
        'Content-Type': 'text/csv; charset=utf-8',
        'Content-Disposition': 'attachment; filename=Beneficiary_Report.csv'
    }

@app.route('/project-employee/add', methods=['POST'])
@login_required
def add_project_employee():
    kebele_id = request.form.get('kebele_id', type=int)
    community_id = request.form.get('community_id', type=int)
    project_type = request.form.get('project_type', 'IDP')

    if current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        kebele = Kebele.query.get(kebele_id)
        if not kebele or kebele.woreda_id != current_user.location_id:
            flash('You can only register employees in your own woreda.', 'danger')
            return redirect(url_for('project_employees'))

    kebele = Kebele.query.get(kebele_id)
    community = Community.query.get(community_id)
    count = ProjectEmployee.query.count() + 1

    if kebele and community:
        emp_id = f"{kebele.code}-{community.code}-{count:03d}"
    else:
        emp_id = f"{count:03d}"

    full_name = request.form.get('full_name')
    national_id = request.form.get('national_id')
    sex = request.form.get('sex')
    age = int(request.form.get('age', 0))
    total_male = int(request.form.get('total_male', 0))
    total_female = int(request.form.get('total_female', 0))
    hh_total = int(request.form.get('hh_total', total_male + total_female))

    # Check duplicate National ID
    if is_national_id_duplicate(national_id):
        flash(f'⚠️ National ID (FUN) "{national_id}" already exists! Please use a unique ID.', 'danger')
        return redirect(url_for('project_employees'))

    new_emp = ProjectEmployee(
        employee_id=emp_id,
        full_name=full_name,
        national_id=national_id,
        sex=sex,
        age=age,
        total_male=total_male,
        total_female=total_female,
        hh_total=hh_total,
        project_type=project_type,
        kebele_id=kebele_id,
        community_id=community_id
    )
    db.session.add(new_emp)
    db.session.commit()

    flash(f'ፕሮጀክት ሰራተኛ "{full_name}" ተመዝግቧል! ID: {emp_id}', 'success')
    return redirect(url_for('project_employees'))
@app.route('/project-employee/edit/<int:employee_id>', methods=['POST'])
@login_required
def edit_project_employee(employee_id):
    emp = ProjectEmployee.query.get_or_404(employee_id)

    if current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        kebele = Kebele.query.get(emp.kebele_id)
        if not kebele or kebele.woreda_id != current_user.location_id:
            flash('You can only edit employees in your own woreda.', 'danger')
            return redirect(url_for('project_employees'))

    new_national_id = request.form.get('national_id', emp.national_id)
    
    # Check duplicate National ID (exclude current employee)
    if is_national_id_duplicate(new_national_id, exclude_emp_id=emp.id):
        flash(f'⚠️ National ID (FUN) "{new_national_id}" already exists! Please use a unique ID.', 'danger')
        return redirect(url_for('project_employees'))

    emp.full_name = request.form.get('full_name', emp.full_name)
    emp.national_id = new_national_id
    emp.sex = request.form.get('sex', emp.sex)
    emp.age = int(request.form.get('age', emp.age))
    emp.total_male = int(request.form.get('total_male', emp.total_male))
    emp.total_female = int(request.form.get('total_female', emp.total_female))
    emp.hh_total = emp.total_male + emp.total_female
    emp.project_type = request.form.get('project_type', emp.project_type)

    new_kebele_id = request.form.get('kebele_id', type=int)
    new_community_id = request.form.get('community_id', type=int)

    if new_kebele_id:
        emp.kebele_id = new_kebele_id
    if new_community_id:
        emp.community_id = new_community_id

    db.session.commit()
    flash('መረጃው ተዘምኗል!', 'success')
    return redirect(url_for('project_employees'))

@app.route('/project-employee/delete/<int:employee_id>')
@login_required
def delete_project_employee(employee_id):
    emp = ProjectEmployee.query.get_or_404(employee_id)

    if current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        kebele = Kebele.query.get(emp.kebele_id)
        if not kebele or kebele.woreda_id != current_user.location_id:
            flash('You can only delete employees in your own woreda.', 'danger')
            return redirect(url_for('project_employees'))

    db.session.delete(emp)
    db.session.commit()
    flash('ሰራተኛው ተሰርዟል!', 'success')
    return redirect(url_for('project_employees'))
@app.route('/project-employee/<int:employee_id>/family/add', methods=['POST'])
@login_required
def add_family_member(employee_id):
    emp = ProjectEmployee.query.get_or_404(employee_id)

    if current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        kebele = Kebele.query.get(emp.kebele_id)
        if not kebele or kebele.woreda_id != current_user.location_id:
            flash('You can only add family for employees in your own woreda.', 'danger')
            return redirect(url_for('project_employees'))

    count = ProjectFamilyMember.query.filter_by(project_employee_id=employee_id).count() + 1
    family_id = f"{emp.employee_id}-{count}"

    full_name = request.form.get('full_name')
    national_id = request.form.get('national_id')
    sex = request.form.get('sex')
    age = int(request.form.get('age', 0))
    relationship = request.form.get('relationship')

    # Check duplicate National ID
    if is_national_id_duplicate(national_id):
        flash(f'⚠️ National ID (FUN) "{national_id}" already exists! Please use a unique ID.', 'danger')
        return redirect(url_for('project_employees'))

    member = ProjectFamilyMember(
        family_id=family_id,
        project_employee_id=employee_id,
        full_name=full_name,
        national_id=national_id,
        sex=sex,
        age=age,
        relationship=relationship
    )
    db.session.add(member)
    db.session.commit()
    flash(f'Family member "{full_name}" registered! ID: {family_id}', 'success')
    return redirect(url_for('project_employees'))
# ==================== family ====================
@app.route('/family/delete/<int:family_id>')
@login_required
def delete_family_member(family_id):
    member = ProjectFamilyMember.query.get_or_404(family_id)
    emp = member.project_employee

    if current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        kebele = Kebele.query.get(emp.kebele_id)
        if not kebele or kebele.woreda_id != current_user.location_id:
            flash('You can only delete family members in your own woreda.', 'danger')
            return redirect(url_for('project_employees'))

    db.session.delete(member)
    db.session.commit()
    flash('Family member deleted!', 'success')
    return redirect(url_for('project_employees'))
# ==================== PAYROLL ====================

@app.route('/payroll')
@login_required
def payroll():
    if current_user.role == ROLE_SUPER_ADMIN:
        employees = Employee.query.all()
    elif current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        employees = get_woreda_employees(current_user.location_id)
    else:
        employees = Employee.query.limit(50).all()

    total_gross = sum(e.salary for e in employees)
    total_deductions = sum(e.income_tax + e.pension + e.afar_development + e.hiv +
                           e.cost_sharing + e.prosperity_party + e.abay +
                           e.loan + e.social + e.fines + e.others_deductible for e in employees)
    total_net = sum(e.net_salary for e in employees)

    return render_template('payroll.html',
                         employees=employees,
                         total_gross=total_gross,
                         total_deductions=total_deductions,
                         total_net=total_net)


# ==================== BACKPAY ====================

@app.route('/backpay')
@login_required
def backpay():
    if current_user.role == ROLE_SUPER_ADMIN:
        pending = Backpay.query.filter_by(status='Pending').all()
        approved = Backpay.query.filter_by(status='Approved').all()
        rejected = Backpay.query.filter_by(status='Rejected').all()
    elif current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        offices = get_woreda_offices(current_user.location_id)
        office_ids = [o.id for o in offices]
        emp_ids = [e.id for e in Employee.query.filter(Employee.office_id.in_(office_ids)).all()] if office_ids else []

        if emp_ids:
            pending = Backpay.query.filter(Backpay.employee_id.in_(emp_ids), Backpay.status == 'Pending').all()
            approved = Backpay.query.filter(Backpay.employee_id.in_(emp_ids), Backpay.status == 'Approved').all()
            rejected = Backpay.query.filter(Backpay.employee_id.in_(emp_ids), Backpay.status == 'Rejected').all()
        else:
            pending, approved, rejected = [], [], []
    else:
        pending = Backpay.query.filter_by(status='Pending').limit(10).all()
        approved = Backpay.query.filter_by(status='Approved').limit(10).all()
        rejected = []

    return render_template('backpay.html', pending=pending, approved=approved, rejected=rejected)


@app.route('/backpay/approve/<int:backpay_id>')
@login_required
def approve_backpay(backpay_id):
    bp = Backpay.query.get_or_404(backpay_id)

    if current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        emp = Employee.query.get(bp.employee_id)
        office = Office.query.get(emp.office_id)
        if office.woreda_id != current_user.location_id:
            flash('You can only approve backpay for your own woreda.', 'danger')
            return redirect(url_for('backpay'))

    bp.status = 'Approved'
    bp.approved_by = current_user.id
    bp.approved_at = db.func.current_timestamp()
    db.session.commit()
    flash('Backpay request approved!', 'success')
    return redirect(url_for('backpay'))


@app.route('/backpay/reject/<int:backpay_id>')
@login_required
def reject_backpay(backpay_id):
    bp = Backpay.query.get_or_404(backpay_id)

    if current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        emp = Employee.query.get(bp.employee_id)
        office = Office.query.get(emp.office_id)
        if office.woreda_id != current_user.location_id:
            flash('You can only reject backpay for your own woreda.', 'danger')
            return redirect(url_for('backpay'))

    bp.status = 'Rejected'
    db.session.commit()
    flash('Backpay request rejected.', 'warning')
    return redirect(url_for('backpay'))


@app.route('/backpay/add', methods=['POST'])
@login_required
def add_backpay():
    employee_id = request.form.get('employee_id')
    backpay_type = request.form.get('backpay_type')
    period = request.form.get('period')
    amount = float(request.form.get('amount', 0))
    reason = request.form.get('reason')

    count = Backpay.query.count() + 1
    request_id = f'BKP-2026-{count:03d}'

    bp = Backpay(
        request_id=request_id,
        employee_id=employee_id,
        backpay_type=backpay_type,
        period=period,
        amount=amount,
        reason=reason,
        status='Pending'
    )
    db.session.add(bp)
    db.session.commit()
    flash('Backpay request submitted successfully!', 'success')
    return redirect(url_for('backpay'))


# ==================== SALARY DIFF ====================

@app.route('/salary-diff')
@login_required
def salary_diff():
    if current_user.role == ROLE_SUPER_ADMIN:
        diffs = SalaryDiff.query.all()
    elif current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        offices = get_woreda_offices(current_user.location_id)
        office_ids = [o.id for o in offices]
        emp_ids = [e.id for e in Employee.query.filter(Employee.office_id.in_(office_ids)).all()] if office_ids else []
        diffs = SalaryDiff.query.filter(SalaryDiff.employee_id.in_(emp_ids)).all() if emp_ids else []
    else:
        diffs = SalaryDiff.query.limit(20).all()

    return render_template('salary_diff.html', diffs=diffs)


@app.route('/salary-diff/add', methods=['POST'])
@login_required
def add_salary_diff():
    employee_id = request.form.get('employee_id')
    adjustment_type = request.form.get('adjustment_type')
    old_grade = request.form.get('old_grade')
    new_grade = request.form.get('new_grade')
    old_salary = float(request.form.get('old_salary', 0)) if request.form.get('old_salary') else None
    new_salary = float(request.form.get('new_salary', 0))
    difference = new_salary - (old_salary or 0)
    effective_date = request.form.get('effective_date')
    reason = request.form.get('reason')

    count = SalaryDiff.query.count() + 1
    adjustment_id = f'SAD-2026-{count:03d}'

    sd = SalaryDiff(
        adjustment_id=adjustment_id,
        employee_id=employee_id,
        adjustment_type=adjustment_type,
        old_grade=old_grade,
        new_grade=new_grade,
        old_salary=old_salary,
        new_salary=new_salary,
        difference=difference,
        effective_date=effective_date,
        reason=reason,
        status='Pending'
    )
    db.session.add(sd)
    db.session.commit()
    flash('Salary adjustment added successfully!', 'success')
    return redirect(url_for('salary_diff'))


# ==================== REPORTS ====================

@app.route('/reports')
@login_required
def reports():
    if current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        woreda = Woreda.query.get(current_user.location_id)
        stats = get_woreda_stats(current_user.location_id)
        return render_template('reports.html', woreda=woreda, stats=stats, role='woreda_admin')
    else:
        return render_template('reports.html', role='super_admin')


# ==================== KEBELE ROUTES ====================

@app.route('/kebeles')
@login_required
@role_required([ROLE_SUPER_ADMIN, ROLE_ADMIN])
def kebeles():
    if current_user.role == ROLE_SUPER_ADMIN:
        all_kebeles = Kebele.query.all()
        all_woredas = Woreda.query.all()
    elif current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        all_kebeles = Kebele.query.filter_by(woreda_id=current_user.location_id).all()
        all_woredas = [Woreda.query.get(current_user.location_id)] if current_user.location_id else []
    else:
        all_kebeles = []
        all_woredas = []

    return render_template('kebeles.html', kebeles=all_kebeles, woredas=all_woredas)

@app.route('/kebele/add', methods=['POST'])
@login_required
@role_required([ROLE_SUPER_ADMIN, ROLE_ADMIN])
def add_kebele():
    name = request.form.get('name')
    code = request.form.get('code')
    woreda_id = request.form.get('woreda_id', type=int)

    # Woreda admin can only create kebeles in their own woreda
    if current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        woreda_id = current_user.location_id

    if not code:
        count = Kebele.query.count() + 1
        code = f'K{count:02d}'

    new_kebele = Kebele(name=name, code=code, woreda_id=woreda_id)
    db.session.add(new_kebele)
    db.session.commit()

    flash(f'ቀበሌ "{name}" ተመዝግቧል!', 'success')
    return redirect(url_for('kebeles'))


@app.route('/kebele/delete/<int:kebele_id>')
@login_required
@role_required([ROLE_SUPER_ADMIN])
def delete_kebele(kebele_id):
    kebele = Kebele.query.get_or_404(kebele_id)
    db.session.delete(kebele)
    db.session.commit()
    flash(f'ቀበሌ "{kebele.name}" ተሰርዟል!', 'success')
    return redirect(url_for('kebeles'))


# ==================== COMMUNITY ROUTES (ጎጥ) ====================

@app.route('/communities')
@login_required
@role_required([ROLE_SUPER_ADMIN, ROLE_ADMIN])
def communities():
    kebele_id = request.args.get('kebele_id')

    if current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        woreda_kebeles = Kebele.query.filter_by(woreda_id=current_user.location_id).all()
        woreda_kebele_ids = [k.id for k in woreda_kebeles]

        if kebele_id:
            if int(kebele_id) in woreda_kebele_ids:
                all_communities = Community.query.filter_by(kebele_id=kebele_id).all()
            else:
                all_communities = []
        else:
            if woreda_kebele_ids:
                all_communities = Community.query.filter(Community.kebele_id.in_(woreda_kebele_ids)).all()
            else:
                all_communities = []
        all_kebeles = woreda_kebeles
    else:
        if kebele_id:
            all_communities = Community.query.filter_by(kebele_id=kebele_id).all()
        else:
            all_communities = Community.query.all()
        all_kebeles = Kebele.query.all()

    return render_template('communities.html', communities=all_communities, kebeles=all_kebeles, kebele_id=kebele_id)

@app.route('/community/add', methods=['POST'])
@login_required
@role_required([ROLE_SUPER_ADMIN, ROLE_ADMIN])
def add_community():
    name = request.form.get('name')
    code = request.form.get('code')
    kebele_id = request.form.get('kebele_id')

    if not code:
        kebele = Kebele.query.get(kebele_id)
        count = Community.query.filter_by(kebele_id=kebele_id).count() + 1
        code = f'{kebele.code}-G{count:02d}' if kebele else f'G{count:02d}'

    new_community = Community(name=name, code=code, kebele_id=kebele_id)
    db.session.add(new_community)
    db.session.commit()

    flash(f'ጎጥ "{name}" ተመዝግቧል!', 'success')
    return redirect(url_for('communities'))


@app.route('/community/delete/<int:community_id>')
@login_required
@role_required([ROLE_SUPER_ADMIN])
def delete_community(community_id):
    community = Community.query.get_or_404(community_id)
    db.session.delete(community)
    db.session.commit()
    flash(f'ጎጥ "{community.name}" ተሰርዟል!', 'success')
    return redirect(url_for('communities'))


# ==================== WOREDA ROUTES ====================

@app.route('/woredas')
@login_required
@role_required([ROLE_SUPER_ADMIN])
def woredas():
    all_woredas = Woreda.query.all()
    return render_template('woredas.html', woredas=all_woredas)


@app.route('/woreda/add', methods=['POST'])
@login_required
@role_required([ROLE_SUPER_ADMIN])
def add_woreda():
    name = request.form.get('name')
    code = request.form.get('code')

    if not code:
        count = Woreda.query.count() + 1
        code = f'W{count:02d}'

    new_woreda = Woreda(name=name, code=code)
    db.session.add(new_woreda)
    db.session.commit()

    flash(f'Woreda "{name}" added successfully!', 'success')
    return redirect(url_for('woredas'))


@app.route('/woreda/delete/<int:woreda_id>')
@login_required
@role_required([ROLE_SUPER_ADMIN])
def delete_woreda(woreda_id):
    woreda = Woreda.query.get_or_404(woreda_id)
    db.session.delete(woreda)
    db.session.commit()
    flash(f'Woreda "{woreda.name}" deleted!', 'success')
    return redirect(url_for('woredas'))


# ==================== OFFICE ROUTES ====================

@app.route('/offices')
@login_required
def offices():
    if current_user.role == ROLE_SUPER_ADMIN:
        woreda_id = request.args.get('woreda_id')
        if woreda_id:
            all_offices = Office.query.filter_by(woreda_id=woreda_id).all()
        else:
            all_offices = Office.query.all()
        all_woredas = Woreda.query.all()
        can_add = True
        can_delete = True
        is_woreda_admin_view = False
    elif current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        all_offices = get_woreda_offices(current_user.location_id)
        all_woredas = [Woreda.query.get(current_user.location_id)]
        can_add = True
        can_delete = False
        is_woreda_admin_view = True
    else:
        all_offices = Office.query.limit(20).all()
        all_woredas = Woreda.query.all()
        can_add = False
        can_delete = False
        is_woreda_admin_view = False

    return render_template('offices.html', offices=all_offices, woredas=all_woredas,
                         can_add=can_add, can_delete=can_delete,
                         is_woreda_admin_view=is_woreda_admin_view)


@app.route('/office/add', methods=['POST'])
@login_required
def add_office():
    name = request.form.get('name')
    code = request.form.get('code')
    woreda_id = request.form.get('woreda_id')
    is_regional = request.form.get('is_regional') == 'on'

    if current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        woreda_id = current_user.location_id
        is_regional = False

    if current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        if int(woreda_id) != current_user.location_id:
            flash('You can only add offices to your own woreda.', 'danger')
            return redirect(url_for('offices'))

    if not code:
        if is_regional:
            count = Office.query.filter_by(is_regional=True).count() + 1
            code = f'R-O{count:02d}'
        else:
            woreda = Woreda.query.get(woreda_id)
            count = Office.query.filter_by(woreda_id=woreda_id).count() + 1
            code = f'{woreda.code}-O{count:02d}' if woreda else f'O{count:02d}'

    new_office = Office(
        name=name,
        code=code,
        woreda_id=woreda_id if not is_regional else None,
        is_regional=is_regional
    )
    db.session.add(new_office)
    db.session.commit()

    flash(f'Office "{name}" added successfully!', 'success')
    return redirect(url_for('offices'))


@app.route('/office/delete/<int:office_id>')
@login_required
@role_required([ROLE_SUPER_ADMIN])
def delete_office(office_id):
    office = Office.query.get_or_404(office_id)
    db.session.delete(office)
    db.session.commit()
    flash(f'Office "{office.name}" deleted!', 'success')
    return redirect(url_for('offices'))


# ==================== DEPARTMENT ROUTES ====================

@app.route('/departments')
@login_required
@role_required([ROLE_SUPER_ADMIN])
def departments():
    office_id = request.args.get('office_id')
    if office_id:
        all_departments = Department.query.filter_by(office_id=office_id).all()
    else:
        all_departments = Department.query.all()
    all_offices = Office.query.all()
    return render_template('departments.html', departments=all_departments, offices=all_offices)


@app.route('/department/add', methods=['POST'])
@login_required
@role_required([ROLE_SUPER_ADMIN])
def add_department():
    name = request.form.get('name')
    code = request.form.get('code')
    office_id = request.form.get('office_id')

    if not code:
        office = Office.query.get(office_id)
        count = Department.query.filter_by(office_id=office_id).count() + 1
        code = f'{office.code}-D{count:02d}' if office else f'D{count:02d}'

    new_department = Department(name=name, code=code, office_id=office_id)
    db.session.add(new_department)
    db.session.commit()

    flash(f'Department "{name}" added successfully!', 'success')
    return redirect(url_for('departments'))


@app.route('/department/delete/<int:dept_id>')
@login_required
@role_required([ROLE_SUPER_ADMIN])
def delete_department(dept_id):
    dept = Department.query.get_or_404(dept_id)
    db.session.delete(dept)
    db.session.commit()
    flash(f'Department "{dept.name}" deleted!', 'success')
    return redirect(url_for('departments'))


# ==================== USER ROUTES ====================

@app.route('/users')
@login_required
@role_required([ROLE_SUPER_ADMIN])
def users():
    all_users = User.query.all()
    all_woredas = Woreda.query.all()
    all_offices = Office.query.all()
    all_departments = Department.query.all()
    return render_template(
        'users.html',
        users=all_users,
        all_woredas=all_woredas,
        all_offices=all_offices,
        all_departments=all_departments
    )


@app.route('/user/add', methods=['POST'])
@login_required
@role_required([ROLE_SUPER_ADMIN])
def add_user():
    username = request.form.get('username')
    full_name = request.form.get('full_name')
    password = request.form.get('password')
    role = request.form.get('role')

    location_type = None
    location_id = None

    if role == 'admin':
        location_type = 'woreda'
        location_id = request.form.get('woreda_id', type=int)
    elif role == 'office_admin':
        location_type = 'office'
        location_id = request.form.get('office_id', type=int)

    new_user = User(
        username=username,
        full_name=full_name,
        password_hash=generate_password_hash(password),
        role=role,
        location_type=location_type,
        location_id=location_id
    )

    db.session.add(new_user)
    db.session.commit()

    flash('User added successfully!', 'success')
    return redirect(url_for('users'))


@app.route('/user/edit/<int:user_id>', methods=['POST'])
@login_required
@role_required([ROLE_SUPER_ADMIN])
def edit_user(user_id):
    user = User.query.get_or_404(user_id)

    user.full_name = request.form.get('full_name', user.full_name)
    user.role = request.form.get('role', user.role)

    role = request.form.get('role')
    if role == 'admin':
        user.location_type = 'woreda'
        user.location_id = request.form.get('woreda_id', type=int)
    elif role == 'office_admin':
        user.location_type = 'office'
        user.location_id = request.form.get('office_id', type=int)
    else:
        user.location_type = None
        user.location_id = None

    new_password = request.form.get('password')
    if new_password and len(new_password) > 0:
        user.password_hash = generate_password_hash(new_password)

    db.session.commit()
    flash(f'User "{user.username}" updated successfully!', 'success')
    return redirect(url_for('users'))


@app.route('/user/delete/<int:user_id>')
@login_required
@role_required([ROLE_SUPER_ADMIN])
def delete_user(user_id):
    user = User.query.get_or_404(user_id)
    if user.role == ROLE_SUPER_ADMIN:
        flash('Cannot delete Super Admin account!', 'danger')
        return redirect(url_for('users'))

    db.session.delete(user)
    db.session.commit()
    flash(f'User "{user.username}" deleted successfully!', 'success')
    return redirect(url_for('users'))


# ==================== PAYROLL MANAGEMENT ====================

@app.route('/payroll/list')
@login_required
def payroll_list():
    if current_user.role == ROLE_SUPER_ADMIN:
        payrolls = Payroll.query.order_by(Payroll.created_at.desc()).all()
    elif current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        offices = get_woreda_offices(current_user.location_id)
        office_ids = [o.id for o in offices]
        if office_ids:
            payrolls = Payroll.query.filter(Payroll.office_id.in_(office_ids)).order_by(Payroll.created_at.desc()).all()
        else:
            payrolls = []
    else:
        payrolls = Payroll.query.order_by(Payroll.created_at.desc()).limit(50).all()
    return render_template('payroll_list.html', payrolls=payrolls)


@app.route('/payroll/create', methods=['GET', 'POST'])
@login_required
def create_payroll():
    if request.method == 'POST':
        office_id = request.form.get('office_id', type=int)
        month = request.form.get('month', type=int)
        year = request.form.get('year', type=int)
        payment_method = request.form.get('payment_method', 'bank')

        requested_status = request.form.get('status', 'draft')
        if current_user.role == ROLE_ADMIN:
            status = 'draft'
        else:
            status = requested_status

        office = Office.query.get_or_404(office_id)

        if current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
            if office.woreda_id != current_user.location_id:
                flash('You can only create payroll for offices in your woreda.', 'danger')
                return redirect(url_for('payroll_list'))

        existing_payroll = Payroll.query.filter_by(
            office_id=office_id,
            payroll_month=month,
            payroll_year=year
        ).first()

        if existing_payroll:
            if existing_payroll.status == 'draft':
                flash(f'⚠️ A draft payroll for {office.name} ({month}/{year}) already exists.', 'warning')
            else:
                flash(f'⚠️ A finalized payroll for {office.name} ({month}/{year}) already exists.', 'warning')
            return redirect(url_for('payroll_list'))

        employees = Employee.query.filter_by(office_id=office_id, status='Active').all()
        if not employees:
            flash('No active employees found in this office.', 'warning')
            return redirect(url_for('payroll_list'))

        total_emp = len(employees)
        total_gross = 0
        total_ded = 0
        total_net = 0

        payroll = Payroll(
            office_id=office_id,
            payroll_month=month,
            payroll_year=year,
            total_employees=total_emp,
            payment_method=payment_method,
            status=status,
            created_by=current_user.id
        )
        db.session.add(payroll)
        db.session.flush()

        for emp in employees:
            emp.calculate_all()

            gross = emp.salary
            deductions = (emp.income_tax + emp.pension1 + emp.afar_development +
                         emp.hiv + emp.cost_sharing + emp.prosperity_party +
                         emp.abay + emp.loan + emp.social + emp.fines + emp.others_deductible)
            net = gross - deductions

            total_gross += gross
            total_ded += deductions
            total_net += net

            detail = PayrollDetail(
                payroll_id=payroll.id,
                employee_id=emp.id,
                gross_salary=gross,
                income_tax=emp.income_tax,
                pension1=emp.pension1,
                afar_development=emp.afar_development,
                hiv=emp.hiv,
                cost_sharing=emp.cost_sharing,
                prosperity_party=emp.prosperity_party,
                abay=emp.abay,
                loan=emp.loan,
                social=emp.social,
                fines=emp.fines,
                others_deductible=emp.others_deductible,
                total_deductions=deductions,
                net_salary=net
            )
            db.session.add(detail)

        payroll.total_gross = total_gross
        payroll.total_deductions = total_ded
        payroll.total_net = total_net

        db.session.commit()

        action = 'finalized' if status == 'final' else 'created as draft'
        flash(f'Payroll for {office.name} ({total_emp} employees) {action} successfully!', 'success')
        return redirect(url_for('payroll_list'))

    if current_user.role == ROLE_SUPER_ADMIN:
        offices = Office.query.all()
    elif current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        offices = get_woreda_offices(current_user.location_id)
    else:
        offices = Office.query.limit(50).all()

    return render_template('payroll_form.html', offices=offices, user_role=current_user.role)


@app.route('/payroll/view/<int:payroll_id>')
@login_required
def view_payroll(payroll_id):
    payroll = Payroll.query.get_or_404(payroll_id)

    if current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        if payroll.office.woreda_id != current_user.location_id:
            flash('You can only view payrolls for your woreda.', 'danger')
            return redirect(url_for('payroll_list'))

    return render_template('payroll_view.html',
                         payroll=payroll,
                         employees=payroll.details,
                         total_gross=payroll.total_gross,
                         total_deductions=payroll.total_deductions,
                         total_net=payroll.total_net)


@app.route('/payroll/finalize/<int:payroll_id>', methods=['POST'])
@login_required
def finalize_payroll(payroll_id):
    payroll = Payroll.query.get_or_404(payroll_id)

    if current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        if payroll.office.woreda_id != current_user.location_id:
            flash('You can only finalize payrolls for your woreda.', 'danger')
            return redirect(url_for('payroll_list'))

    if payroll.status == 'final':
        flash('This payroll is already finalized.', 'warning')
        return redirect(url_for('payroll_list'))

    payroll.status = 'final'
    payroll.finalized_at = db.func.current_timestamp()
    payroll.finalized_by = current_user.id
    db.session.commit()
    flash(f'Payroll for {payroll.office.name} finalized successfully!', 'success')
    return redirect(url_for('payroll_list'))


@app.route('/payroll/revert/<int:payroll_id>', methods=['POST'])
@login_required
def revert_payroll(payroll_id):
    if current_user.role != ROLE_SUPER_ADMIN:
        flash('Only Super Admin can revert payrolls.', 'danger')
        return redirect(url_for('payroll_list'))

    payroll = Payroll.query.get_or_404(payroll_id)
    if payroll.status == 'draft':
        flash('This payroll is already in draft status.', 'warning')
        return redirect(url_for('payroll_list'))

    payroll.status = 'draft'
    payroll.finalized_at = None
    payroll.finalized_by = None
    db.session.commit()
    flash(f'Payroll for {payroll.office.name} reverted to draft.', 'success')
    return redirect(url_for('payroll_list'))


@app.route('/payroll/delete/<int:payroll_id>', methods=['POST'])
@login_required
def delete_payroll(payroll_id):
    payroll = Payroll.query.get_or_404(payroll_id)

    if current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        if payroll.office.woreda_id != current_user.location_id:
            flash('You can only delete payrolls for your woreda.', 'danger')
            return redirect(url_for('payroll_list'))

    if payroll.status != 'draft':
        flash('Only draft payrolls can be deleted.', 'danger')
        return redirect(url_for('payroll_list'))

    PayrollDetail.query.filter_by(payroll_id=payroll_id).delete()

    db.session.delete(payroll)
    db.session.commit()
    flash(f'Payroll for {payroll.office.name} ({payroll.payroll_month}/{payroll.payroll_year}) deleted successfully!', 'success')
    return redirect(url_for('payroll_list'))


@app.route('/payroll/payslip/<int:payroll_id>')
@login_required
def payslip(payroll_id):
    payroll = Payroll.query.get_or_404(payroll_id)

    if current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        if payroll.office.woreda_id != current_user.location_id:
            flash('You can only view payslips for your woreda.', 'danger')
            return redirect(url_for('payroll_list'))

    return render_template('payslip.html',
                         payroll=payroll,
                         payroll_month=payroll.payroll_month,
                         payroll_year=payroll.payroll_year,
                         generated_at=datetime.now().strftime('%Y-%m-%d'))


@app.route('/payroll/export-bank/<int:payroll_id>')
@login_required
def export_bank(payroll_id):
    import csv
    import io

    payroll = Payroll.query.get_or_404(payroll_id)

    if current_user.role == ROLE_ADMIN and current_user.location_type == 'woreda':
        if payroll.office.woreda_id != current_user.location_id:
            flash('You can only export for your woreda.', 'danger')
            return redirect(url_for('payroll_list'))

    if payroll.status != 'final':
        flash('Only finalized payrolls can be exported.', 'warning')
        return redirect(url_for('payroll_list'))

    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(['Employee ID', 'Name', 'Account Number', 'Net Salary', 'Payment Method', 'Month', 'Year', 'Office'])

    for detail in payroll.details:
        emp = detail.employee
        if emp.account_number and emp.account_number.strip():
            payment_method = 'Bank'
            account_num = emp.account_number.strip()
        else:
            payment_method = 'Cash'
            account_num = 'N/A - Cash Payment'

        writer.writerow([
            emp.emp_id,
            emp.employee_name_a,
            account_num,
            f"{detail.net_salary:.2f}",
            payment_method,
            payroll.payroll_month,
            payroll.payroll_year,
            payroll.office.name
        ])

    output.seek(0)
    return output.getvalue(), 200, {
        'Content-Type': 'text/csv',
        'Content-Disposition': f'attachment; filename=bank_export_{payroll.office.code}_{payroll.payroll_month}_{payroll.payroll_year}.csv'
    }


# ==================== RUN APP ====================

if __name__ == '__main__':
    with app.app_context():
        try:
            db.create_all()
            create_default_admin()
            create_default_locations()
            create_default_kebeles()
            create_sample_employees()
            create_sample_backpay()
            create_sample_salary_diffs()
            print("\n✅ Database initialized successfully!")
        except Exception as e:
            print(f"\n⚠️ Error during initialization: {e}")
            print("Continuing with app startup...")
    app.run(debug=True)