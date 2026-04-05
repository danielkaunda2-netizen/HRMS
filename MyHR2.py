import streamlit as st
import pandas as pd
from datetime import datetime, date
import sqlite3
import os
import smtplib
import ssl
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from io import BytesIO
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

# ====================== CONFIG ======================
st.set_page_config(page_title="Kaunda HRMS", layout="wide")
st.title("🧑‍💼 Kaunda HR Management System")

# ====================== DATABASE SETUP ======================
conn = sqlite3.connect("hr_system.db", check_same_thread=False)
cursor = conn.cursor()

def init_db():
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS employees (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            employee_id TEXT UNIQUE,
            position TEXT,
            department TEXT,
            email TEXT,
            phone TEXT,
            national_id TEXT,
            hire_date DATE,
            contract_type TEXT DEFAULT 'Permanent',
            status TEXT DEFAULT 'active',
            emergency_contact_name TEXT,
            emergency_contact_phone TEXT,
            address TEXT,
            notes TEXT,
            created_at DATE DEFAULT (date('now'))
        )
    ''')

    cursor.execute('''
        CREATE TABLE IF NOT EXISTS payroll_settings (
            employee_id INTEGER PRIMARY KEY,
            basic_salary REAL DEFAULT 0.0,
            housing_allowance REAL DEFAULT 0.0,
            transport_allowance REAL DEFAULT 0.0,
            other_allowance REAL DEFAULT 0.0,
            tax_rate REAL DEFAULT 0.0,
            pension_rate REAL DEFAULT 0.0,
            other_deduction REAL DEFAULT 0.0,
            currency TEXT DEFAULT 'ZMW',
            updated_at DATE,
            FOREIGN KEY(employee_id) REFERENCES employees(id)
        )
    ''')

    cursor.execute('''
        CREATE TABLE IF NOT EXISTS payroll_runs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            period_year INTEGER,
            period_month INTEGER,
            run_date DATE,
            status TEXT DEFAULT 'draft',
            notes TEXT
        )
    ''')

    cursor.execute('''
        CREATE TABLE IF NOT EXISTS payroll_payments (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            run_id INTEGER,
            employee_id INTEGER,
            basic_salary REAL,
            allowances REAL,
            gross_pay REAL,
            tax REAL,
            pension REAL,
            other_deduction REAL,
            net_pay REAL,
            payment_date DATE,
            status TEXT DEFAULT 'pending',
            FOREIGN KEY(run_id) REFERENCES payroll_runs(id),
            FOREIGN KEY(employee_id) REFERENCES employees(id)
        )
    ''')

    # ---- System Settings Table ----
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS system_settings (
            key TEXT PRIMARY KEY,
            value TEXT
        )
    ''')

    # ---- Notification Log Table ----
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS notification_log (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            sent_at DATETIME DEFAULT (datetime('now')),
            subject TEXT,
            recipient TEXT,
            body TEXT,
            status TEXT DEFAULT 'sent'
        )
    ''')

    # ---- Alert Rules Table ----
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS alert_rules (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            rule_name TEXT,
            rule_type TEXT,
            threshold_days INTEGER DEFAULT 30,
            enabled INTEGER DEFAULT 1,
            created_at DATE DEFAULT (date('now'))
        )
    ''')

    # Seed default alert rules
    cursor.execute("SELECT COUNT(*) FROM alert_rules")
    if cursor.fetchone()[0] == 0:
        default_rules = [
            ("Contract Expiry Warning", "contract_expiry", 30, 1),
            ("Probation Period End", "probation_end", 14, 1),
            ("Payroll Processed Notification", "payroll_processed", 0, 1),
            ("New Employee Added", "new_employee", 0, 1),
        ]
        cursor.executemany(
            "INSERT INTO alert_rules (rule_name, rule_type, threshold_days, enabled) VALUES (?,?,?,?)",
            default_rules
        )

    # Migration for existing employees table
    existing_cols = [row[1] for row in cursor.execute("PRAGMA table_info(employees)").fetchall()]
    new_cols = {
        "employee_id": "TEXT",
        "national_id": "TEXT",
        "contract_type": "TEXT DEFAULT 'Permanent'",
        "emergency_contact_name": "TEXT",
        "emergency_contact_phone": "TEXT",
        "address": "TEXT",
        "notes": "TEXT",
        "created_at": "DATE DEFAULT (date('now'))"
    }
    for col, col_type in new_cols.items():
        if col not in existing_cols:
            cursor.execute(f"ALTER TABLE employees ADD COLUMN {col} {col_type}")

    conn.commit()

init_db()

# ====================== SETTINGS HELPERS ======================
def get_setting(key, default=""):
    try:
        cursor.execute("SELECT value FROM system_settings WHERE key = ?", (key,))
        row = cursor.fetchone()
        return row[0] if row else default
    except:
        return default

def save_setting(key, value):
    cursor.execute("INSERT OR REPLACE INTO system_settings (key, value) VALUES (?, ?)", (key, value))
    conn.commit()

# ====================== LOGIN PAGE ======================
def init_login_session():
    if "logged_in" not in st.session_state:
        st.session_state.logged_in = False
    if "user_role" not in st.session_state:
        st.session_state.user_role = None
    if "username" not in st.session_state:
        st.session_state.username = None

def show_login_page():
    # Custom CSS for HR theme with seagreen
    st.markdown("""
    <style>
    .login-container {
        background: linear-gradient(135deg, #E8F5E8 0%, #C8E6C9 100%);
        padding: 40px;
        border-radius: 15px;
        box-shadow: 0 8px 32px rgba(46, 139, 87, 0.3);
        border: 1px solid #A5D6A7;
        margin: 20px 0;
    }
    .login-title {
        color: #2E7D32;
        text-align: center;
        font-size: 2em;
        margin-bottom: 30px;
        font-weight: bold;
    }
    .stTextInput > div > div > input {
        border: 2px solid #4CAF50;
        border-radius: 8px;
        padding: 10px;
        font-size: 16px;
    }
    .stTextInput > div > div > input:focus {
        border-color: #2E7D32;
        box-shadow: 0 0 0 2px rgba(76, 175, 80, 0.2);
    }
    .stButton > button {
        background: linear-gradient(135deg, #4CAF50 0%, #388E3C 100%);
        color: white;
        border: none;
        border-radius: 8px;
        padding: 12px 24px;
        font-size: 16px;
        font-weight: bold;
        width: 100%;
        transition: all 0.3s ease;
    }
    .stButton > button:hover {
        background: linear-gradient(135deg, #388E3C 0%, #2E7D32 100%);
        transform: translateY(-2px);
        box-shadow: 0 4px 12px rgba(76, 175, 80, 0.4);
    }
    </style>
    """, unsafe_allow_html=True)

    col1, col2, col3 = st.columns([1, 2, 1])
    with col2:
        st.markdown('<div class="login-container">', unsafe_allow_html=True)
        st.markdown('<h2 class="login-title">🔐 Admin Login</h2>', unsafe_allow_html=True)

        admin_user = get_setting("admin_username", "admin")
        admin_pass = get_setting("admin_password", "admin123")

        with st.form("login_form"):
            username = st.text_input("Username", placeholder="Enter admin username")
            password = st.text_input("Password", type="password", placeholder="Enter admin password")

            if st.form_submit_button("Login", use_container_width=True):
                if username == admin_user and password == admin_pass:
                    st.session_state.logged_in = True
                    st.session_state.user_role = "admin"
                    st.session_state.username = username
                    st.success("✅ Login successful!")
                    st.rerun()
                else:
                    st.error("❌ Invalid credentials. Please contact your administrator.")
        st.markdown('</div>', unsafe_allow_html=True)

# ====================== EMAIL FUNCTIONS ======================
def send_email(subject, body, recipient=None, html_body=None):
    """Send an email via SMTP using saved settings."""
    smtp_host   = get_setting("smtp_host", "")
    smtp_port   = get_setting("smtp_port", "587")
    smtp_user   = get_setting("smtp_user", "")
    smtp_pass   = get_setting("smtp_password", "")
    from_name   = get_setting("company_name", "Kaunda HRMS")
    admin_email = get_setting("admin_email", "")

    to_email = recipient or admin_email

    if not all([smtp_host, smtp_user, smtp_pass, to_email]):
        return False, "Email settings not fully configured. Please update Settings → Email Configuration."

    try:
        msg = MIMEMultipart("alternative")
        msg["Subject"] = subject
        msg["From"]    = f"{from_name} <{smtp_user}>"
        msg["To"]      = to_email

        msg.attach(MIMEText(body, "plain"))
        if html_body:
            msg.attach(MIMEText(html_body, "html"))

        context = ssl.create_default_context()
        port = int(smtp_port)
        if port == 465:
            with smtplib.SMTP_SSL(smtp_host, port, context=context) as server:
                server.login(smtp_user, smtp_pass)
                server.sendmail(smtp_user, to_email, msg.as_string())
        else:
            with smtplib.SMTP(smtp_host, port) as server:
                server.ehlo()
                server.starttls(context=context)
                server.login(smtp_user, smtp_pass)
                server.sendmail(smtp_user, to_email, msg.as_string())

        # Log success
        cursor.execute(
            "INSERT INTO notification_log (subject, recipient, body, status) VALUES (?,?,?,?)",
            (subject, to_email, body, "sent")
        )
        conn.commit()
        return True, "Email sent successfully!"

    except Exception as e:
        cursor.execute(
            "INSERT INTO notification_log (subject, recipient, body, status) VALUES (?,?,?,?)",
            (subject, to_email, body, f"failed: {e}")
        )
        conn.commit()
        return False, f"Email error: {e}"

def build_html_email(title, content_rows, footer=""):
    company = get_setting("company_name", "Kaunda HRMS")
    rows_html = "".join(
        f"<tr><td style='padding:6px 12px;border-bottom:1px solid #eee;font-weight:bold;width:40%;color:#555'>{k}</td>"
        f"<td style='padding:6px 12px;border-bottom:1px solid #eee;color:#222'>{v}</td></tr>"
        for k, v in content_rows
    )
    return f"""
    <html><body style='font-family:Arial,sans-serif;background:#f4f6f8;margin:0;padding:20px'>
    <div style='max-width:600px;margin:auto;background:#fff;border-radius:8px;overflow:hidden;box-shadow:0 2px 8px rgba(0,0,0,0.1)'>
      <div style='background:#366092;padding:20px 30px;color:white'>
        <h2 style='margin:0'>🧑‍💼 {company}</h2>
        <p style='margin:4px 0 0;font-size:14px;opacity:.9'>{title}</p>
      </div>
      <div style='padding:24px 30px'>
        <table style='width:100%;border-collapse:collapse'>{rows_html}</table>
        {f'<p style="margin-top:20px;color:#777;font-size:13px">{footer}</p>' if footer else ''}
      </div>
      <div style='background:#f0f0f0;padding:12px 30px;font-size:12px;color:#999;text-align:center'>
        Sent by {company} HRMS &bull; {datetime.now().strftime('%d %b %Y %H:%M')}
      </div>
    </div></body></html>
    """

# ====================== HELPER: Excel Export ======================
def export_to_excel(dataframes_dict, filename):
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        for sheet_name, df in dataframes_dict.items():
            df.to_excel(writer, sheet_name=sheet_name, index=False)
            worksheet = writer.sheets[sheet_name]
            for cell in worksheet[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
                cell.alignment = Alignment(horizontal="center", vertical="center")
            for column in worksheet.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                worksheet.column_dimensions[column_letter].width = adjusted_width
    output.seek(0)
    return output

init_login_session()

if not st.session_state.logged_in:
    show_login_page()
    st.stop()

# ====================== HELPER FUNCTIONS ======================
def get_employees():
    try:
        return pd.read_sql("SELECT * FROM employees ORDER BY name", conn)
    except Exception as e:
        st.error(f"Error fetching employees: {e}")
        return pd.DataFrame()

def get_today():
    return datetime.now().date()

def get_current_period():
    now = datetime.now()
    return now.year, now.month

def calculate_pay(emp_id, basic, housing, transport, other_all, tax_rate, pension_rate, other_ded):
    allowances = housing + transport + other_all
    gross = basic + allowances
    tax = gross * tax_rate
    pension = gross * pension_rate
    deductions = tax + pension + other_ded
    net = gross - deductions
    return {
        "basic_salary": basic,
        "allowances": allowances,
        "gross_pay": gross,
        "tax": tax,
        "pension": pension,
        "other_deduction": other_ded,
        "net_pay": net
    }

def generate_employee_id(department):
    dept_code = department[:3].upper() if department else "EMP"
    cursor.execute("SELECT COUNT(*) FROM employees")
    count = cursor.fetchone()[0] + 1
    return f"EMP-{dept_code}-{count:03d}"

DEPARTMENTS = [
    "Human Resources", "Finance", "Information Technology", "Operations",
    "Sales & Marketing", "Administration", "Legal", "Procurement",
    "Customer Service", "Engineering", "Management", "Other"
]
CONTRACT_TYPES = ["Permanent", "Fixed-Term", "Contract", "Part-Time", "Internship", "Probation"]
STATUS_OPTIONS  = ["active", "inactive", "suspended", "terminated", "on_leave"]

# ====================== SIDEBAR NAVIGATION ======================
st.sidebar.markdown(f"**Logged in as:** {st.session_state.username.upper()}")
if st.sidebar.button("🚪 Logout", use_container_width=True):
    for k in ["logged_in","user_role","username"]:
        st.session_state[k] = None if k != "logged_in" else False
    st.rerun()

st.sidebar.divider()

menu = st.sidebar.radio("📋 Menu", [
    "👤 Employee Database",
    "💰 Payroll",
    "🚨 Alerts Dashboard",
    "📧 Notifications",
    "📊 Reports",
    "📅 Attendance",
    "⚙️ Settings",
])

# ============================================================
# ====================== EMPLOYEE DATABASE ===================
# ============================================================
if menu == "👤 Employee Database":
    st.header("👤 Employee Database")

    tab_list, tab_add, tab_edit, tab_delete, tab_export = st.tabs([
        "📋 All Employees", "➕ Add Employee", "✏️ Edit Employee", "🗑️ Remove Employee", "📥 Export"
    ])

    with tab_list:
        st.subheader("All Employees")
        employees = get_employees()
        if not employees.empty:
            col1, col2, col3, col4 = st.columns(4)
            col1.metric("Total Employees", len(employees))
            col2.metric("Active", len(employees[employees["status"] == "active"]))
            col3.metric("Inactive / Other", len(employees[employees["status"] != "active"]))
            col4.metric("Departments", employees["department"].nunique())
            st.divider()
        with st.expander("🔍 Filter Employees", expanded=False):
            f_col1, f_col2, f_col3 = st.columns(3)
            with f_col1:
                filter_dept = st.selectbox("Department", ["All"] + DEPARTMENTS)
            with f_col2:
                filter_status = st.selectbox("Status", ["All"] + STATUS_OPTIONS)
            with f_col3:
                filter_contract = st.selectbox("Contract Type", ["All"] + CONTRACT_TYPES)
            search_name = st.text_input("🔎 Search by name or employee ID", "")
        if employees.empty:
            st.info("No employees found. Go to **Add Employee** to get started.")
        else:
            filtered = employees.copy()
            if filter_dept != "All":
                filtered = filtered[filtered["department"] == filter_dept]
            if filter_status != "All":
                filtered = filtered[filtered["status"] == filter_status]
            if filter_contract != "All":
                filtered = filtered[filtered["contract_type"] == filter_contract]
            if search_name:
                filtered = filtered[
                    filtered["name"].str.contains(search_name, case=False, na=False) |
                    filtered["employee_id"].astype(str).str.contains(search_name, case=False, na=False)
                ]
            display_cols = ["employee_id","name","position","department","email","phone","hire_date","contract_type","status"]
            display_cols = [c for c in display_cols if c in filtered.columns]
            st.dataframe(filtered[display_cols], use_container_width=True, hide_index=True)
            st.caption(f"Showing {len(filtered)} of {len(employees)} employees")
            if not filtered.empty:
                with st.expander("👁️ View Full Profile"):
                    sel_name = st.selectbox("Select employee to view full details", filtered["name"])
                    emp_data = filtered[filtered["name"] == sel_name].iloc[0]
                    c1, c2 = st.columns(2)
                    with c1:
                        st.markdown("**Personal Details**")
                        st.write(f"🪪 **Employee ID:** {emp_data.get('employee_id','—')}")
                        st.write(f"👤 **Full Name:** {emp_data['name']}")
                        st.write(f"🪪 **National ID:** {emp_data.get('national_id','—')}")
                        st.write(f"📧 **Email:** {emp_data.get('email','—')}")
                        st.write(f"📞 **Phone:** {emp_data.get('phone','—')}")
                        st.write(f"🏠 **Address:** {emp_data.get('address','—')}")
                    with c2:
                        st.markdown("**Employment Details**")
                        st.write(f"💼 **Position:** {emp_data.get('position','—')}")
                        st.write(f"🏢 **Department:** {emp_data.get('department','—')}")
                        st.write(f"📅 **Hire Date:** {emp_data.get('hire_date','—')}")
                        st.write(f"📄 **Contract Type:** {emp_data.get('contract_type','—')}")
                        st.write(f"🟢 **Status:** {str(emp_data.get('status','—')).upper()}")
                        st.write(f"🆘 **Emergency Contact:** {emp_data.get('emergency_contact_name','—')} — {emp_data.get('emergency_contact_phone','—')}")
                    if emp_data.get("notes"):
                        st.markdown("**Notes**")
                        st.info(emp_data["notes"])

    with tab_add:
        st.subheader("➕ Add New Employee")
        with st.form("add_employee_form", clear_on_submit=True):
            st.markdown("#### 👤 Personal Information")
            a1, a2 = st.columns(2)
            with a1:
                new_name       = st.text_input("Full Name *", placeholder="e.g. Mwamba Kaputo")
                new_email      = st.text_input("Email Address", placeholder="e.g. mwamba@company.co.zm")
                new_phone      = st.text_input("Phone Number", placeholder="e.g. +260 97 1234567")
                new_national_id= st.text_input("National ID / Passport No.", placeholder="e.g. 123456/78/1")
            with a2:
                new_address        = st.text_area("Residential Address", placeholder="e.g. Plot 12, Kabulonga, Lusaka", height=68)
                new_emergency_name = st.text_input("Emergency Contact Name", placeholder="e.g. Grace Kaputo")
                new_emergency_phone= st.text_input("Emergency Contact Phone", placeholder="e.g. +260 96 7654321")
            st.divider()
            st.markdown("#### 💼 Employment Details")
            b1, b2 = st.columns(2)
            with b1:
                new_position  = st.text_input("Position / Job Title *", placeholder="e.g. Accountant")
                new_dept      = st.selectbox("Department *", DEPARTMENTS)
                new_hire_date = st.date_input("Hire Date", value=get_today())
            with b2:
                new_contract  = st.selectbox("Contract Type", CONTRACT_TYPES)
                new_status    = st.selectbox("Status", STATUS_OPTIONS)
            new_notes = st.text_area("Notes / Remarks", placeholder="Optional internal notes", height=60)
            submitted = st.form_submit_button("➕ Add Employee", use_container_width=True)
            if submitted:
                if not new_name or not new_position:
                    st.error("Full Name and Position are required.")
                else:
                    emp_id = generate_employee_id(new_dept)
                    try:
                        cursor.execute('''
                            INSERT INTO employees
                            (name, employee_id, position, department, email, phone, national_id,
                             hire_date, contract_type, status, emergency_contact_name,
                             emergency_contact_phone, address, notes)
                            VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)
                        ''', (new_name, emp_id, new_position, new_dept, new_email, new_phone,
                              new_national_id, str(new_hire_date), new_contract, new_status,
                              new_emergency_name, new_emergency_phone, new_address, new_notes))
                        conn.commit()
                        st.success(f"✅ Employee **{new_name}** added with ID `{emp_id}`")
                        # Auto-notify if rule enabled
                        rules = pd.read_sql(
                            "SELECT * FROM alert_rules WHERE rule_type='new_employee' AND enabled=1", conn)
                        if not rules.empty:
                            plain = f"New employee added:\nName: {new_name}\nPosition: {new_position}\nDepartment: {new_dept}\nEmployee ID: {emp_id}\nHire Date: {new_hire_date}"
                            html  = build_html_email("New Employee Added", [
                                ("Name", new_name), ("Position", new_position),
                                ("Department", new_dept), ("Employee ID", emp_id),
                                ("Hire Date", str(new_hire_date))
                            ])
                            ok, msg = send_email(f"New Employee: {new_name}", plain, html_body=html)
                            if ok:
                                st.info("📧 Notification email sent to admin.")
                    except Exception as e:
                        st.error(f"Error adding employee: {e}")

    with tab_edit:
        st.subheader("✏️ Edit Employee")
        employees = get_employees()
        if employees.empty:
            st.info("No employees to edit.")
        else:
            sel_emp = st.selectbox("Select employee to edit", employees["name"], key="edit_sel")
            emp_row = employees[employees["name"] == sel_emp].iloc[0]
            with st.form("edit_employee_form"):
                e1, e2 = st.columns(2)
                with e1:
                    edit_name     = st.text_input("Full Name", value=emp_row["name"])
                    edit_email    = st.text_input("Email", value=emp_row.get("email","") or "")
                    edit_phone    = st.text_input("Phone", value=emp_row.get("phone","") or "")
                    edit_position = st.text_input("Position", value=emp_row.get("position","") or "")
                with e2:
                    edit_dept     = st.selectbox("Department", DEPARTMENTS, index=DEPARTMENTS.index(emp_row["department"]) if emp_row["department"] in DEPARTMENTS else 0)
                    edit_contract = st.selectbox("Contract Type", CONTRACT_TYPES, index=CONTRACT_TYPES.index(emp_row["contract_type"]) if emp_row["contract_type"] in CONTRACT_TYPES else 0)
                    edit_status   = st.selectbox("Status", STATUS_OPTIONS, index=STATUS_OPTIONS.index(emp_row["status"]) if emp_row["status"] in STATUS_OPTIONS else 0)
                edit_notes = st.text_area("Notes", value=emp_row.get("notes","") or "")
                if st.form_submit_button("💾 Save Changes"):
                    try:
                        cursor.execute('''
                            UPDATE employees SET name=?, email=?, phone=?, position=?,
                            department=?, contract_type=?, status=?, notes=? WHERE id=?
                        ''', (edit_name, edit_email, edit_phone, edit_position,
                              edit_dept, edit_contract, edit_status, edit_notes, int(emp_row["id"])))
                        conn.commit()
                        st.success("✅ Employee updated successfully.")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Error updating employee: {e}")

    with tab_delete:
        st.subheader("🗑️ Remove Employee")
        employees = get_employees()
        if employees.empty:
            st.info("No employees found.")
        else:
            del_emp = st.selectbox("Select employee to remove", employees["name"])
            st.warning(f"⚠️ Are you sure you want to remove **{del_emp}**? This cannot be undone.")
            if st.button("🗑️ Confirm Delete", type="primary"):
                emp_id = employees[employees["name"] == del_emp]["id"].iloc[0]
                cursor.execute("DELETE FROM employees WHERE id=?", (int(emp_id),))
                conn.commit()
                st.success(f"✅ {del_emp} has been removed.")
                st.rerun()

    with tab_export:
        st.subheader("📥 Export Employee Data")
        employees = get_employees()
        if employees.empty:
            st.info("No employees to export.")
        else:
            export_df = employees[["employee_id","name","position","department","email","phone","hire_date","contract_type","status"]]
            col1, col2 = st.columns(2)
            with col1:
                excel_file = export_to_excel({"Employees": export_df}, "employees")
                st.download_button("📥 Download as Excel", excel_file, f"employees_{datetime.now().strftime('%Y%m%d')}.xlsx",
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", use_container_width=True)
            with col2:
                csv_data = export_df.to_csv(index=False).encode("utf-8")
                st.download_button("📄 Download as CSV", csv_data, f"employees_{datetime.now().strftime('%Y%m%d')}.csv",
                                   mime="text/csv", use_container_width=True)
            st.dataframe(export_df, use_container_width=True, hide_index=True)


# ============================================================
# ====================== PAYROLL MODULE ======================
# ============================================================
elif menu == "💰 Payroll":
    st.header("💰 Payroll Management")
    tab1, tab2, tab3, tab4 = st.tabs(["Salary Settings","Run Payroll","Payroll History","Payslips"])
    employees = get_employees()

    with tab1:
        st.subheader("Set / Update Employee Salaries & Allowances")
        if employees.empty:
            st.warning("No employees yet. Add some in Employee Database first.")
        else:
            try:
                emp_name = st.selectbox("Select Employee", employees["name"])
                emp_id   = employees[employees["name"] == emp_name]["id"].iloc[0]
                settings = pd.read_sql("SELECT * FROM payroll_settings WHERE employee_id = ?", conn, params=[emp_id])
                defaults = settings.iloc[0] if not settings.empty else pd.Series({
                    "basic_salary":0.0,"housing_allowance":0.0,"transport_allowance":0.0,
                    "other_allowance":0.0,"tax_rate":0.0,"pension_rate":0.0,"other_deduction":0.0,"currency":"ZMW"
                })
                with st.form("salary_form"):
                    col1, col2 = st.columns(2)
                    with col1:
                        basic     = st.number_input("Basic Salary (ZMW)", value=float(defaults["basic_salary"]), min_value=0.0, step=100.0)
                        housing   = st.number_input("Housing Allowance", value=float(defaults["housing_allowance"]), min_value=0.0, step=50.0)
                        transport = st.number_input("Transport Allowance", value=float(defaults["transport_allowance"]), min_value=0.0, step=50.0)
                    with col2:
                        other_all   = st.number_input("Other Allowance", value=float(defaults["other_allowance"]), min_value=0.0, step=50.0)
                        tax_rate    = st.number_input("Income Tax Rate (%)", value=float(defaults["tax_rate"])*100, min_value=0.0, max_value=50.0, step=0.5) / 100
                        pension_rate= st.number_input("Pension Contribution (%)", value=float(defaults["pension_rate"])*100, min_value=0.0, max_value=20.0, step=0.5) / 100
                        other_ded   = st.number_input("Other Fixed Deduction (ZMW)", value=float(defaults["other_deduction"]), min_value=0.0, step=10.0)
                    if st.form_submit_button("Save Salary Settings"):
                        cursor.execute('''
                            INSERT OR REPLACE INTO payroll_settings
                            (employee_id, basic_salary, housing_allowance, transport_allowance, other_allowance,
                             tax_rate, pension_rate, other_deduction, currency, updated_at)
                            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, date('now'))
                        ''', (emp_id, basic, housing, transport, other_all, tax_rate, pension_rate, other_ded, "ZMW"))
                        conn.commit()
                        st.success(f"Salary settings saved for {emp_name}")
                        st.rerun()
            except Exception as e:
                st.error(f"Error in salary settings: {e}")

    with tab2:
        st.subheader("Process Monthly Payroll")
        year, month = get_current_period()
        col1, col2 = st.columns([1,3])
        with col1:
            sel_year  = st.number_input("Year", min_value=2020, max_value=2035, value=year)
            sel_month = st.number_input("Month", min_value=1, max_value=12, value=month)
        try:
            run_exists = pd.read_sql("SELECT id, status FROM payroll_runs WHERE period_year=? AND period_month=?",
                                     conn, params=[sel_year, sel_month])
            if not run_exists.empty:
                run_id         = run_exists["id"].iloc[0]
                current_status = run_exists["status"].iloc[0]
                st.info(f"Payroll for {sel_month}/{sel_year} already exists — Status: **{current_status.upper()}**")
            else:
                run_id, current_status = None, None

            if st.button("🔄 Load / Preview Current Month Payroll"):
                if employees.empty:
                    st.error("No employees to process.")
                else:
                    results = []
                    for _, emp in employees.iterrows():
                        sett = pd.read_sql("SELECT * FROM payroll_settings WHERE employee_id=?", conn, params=[emp["id"]])
                        if sett.empty:
                            results.append({"name": emp["name"], "status":"No salary settings","net_pay":0})
                            continue
                        s   = sett.iloc[0]
                        pay = calculate_pay(emp["id"], s["basic_salary"], s["housing_allowance"],
                                            s["transport_allowance"], s["other_allowance"],
                                            s["tax_rate"], s["pension_rate"], s["other_deduction"])
                        results.append({"employee_id": emp["id"], "name": emp["name"],
                                        "basic_salary": pay["basic_salary"],
                                        "gross_pay": pay["gross_pay"],
                                        "net_pay": pay["net_pay"], "status":"Ready"})
                    preview_df = pd.DataFrame(results)
                    st.session_state.payroll_preview       = preview_df
                    st.session_state.current_run_year      = sel_year
                    st.session_state.current_run_month     = sel_month
                    st.dataframe(preview_df.style.format({
                        "basic_salary":"ZMW {:,.2f}","gross_pay":"ZMW {:,.2f}","net_pay":"ZMW {:,.2f}"
                    }), use_container_width=True)
                    st.metric("Total Net Payroll", f"ZMW {preview_df['net_pay'].sum():,.2f}")

            if "payroll_preview" in st.session_state and st.button("💾 PROCESS Payroll for this Month"):
                try:
                    sy = st.session_state.get("current_run_year", sel_year)
                    sm = st.session_state.get("current_run_month", sel_month)
                    existing_run = pd.read_sql("SELECT id FROM payroll_runs WHERE period_year=? AND period_month=?",
                                              conn, params=[sy, sm])
                    if not existing_run.empty:
                        run_id = existing_run["id"].iloc[0]
                    else:
                        cursor.execute("INSERT INTO payroll_runs (period_year, period_month, run_date, status) VALUES (?,?,date('now'),'processed')",
                                       (sy, sm))
                        run_id = cursor.lastrowid
                        conn.commit()
                    preview = st.session_state.payroll_preview
                    total_net = 0
                    for _, row in preview.iterrows():
                        if row["status"] != "Ready":
                            continue
                        eid  = int(row["employee_id"])
                        sett = pd.read_sql("SELECT * FROM payroll_settings WHERE employee_id=?", conn, params=[eid]).iloc[0]
                        pay  = calculate_pay(eid, sett["basic_salary"], sett["housing_allowance"],
                                             sett["transport_allowance"], sett["other_allowance"],
                                             sett["tax_rate"], sett["pension_rate"], sett["other_deduction"])
                        total_net += pay["net_pay"]
                        cursor.execute('''
                            INSERT INTO payroll_payments
                            (run_id, employee_id, basic_salary, allowances, gross_pay, tax, pension, other_deduction, net_pay, payment_date, status)
                            VALUES (?,?,?,?,?,?,?,?,?,date('now'),'pending')
                        ''', (run_id, eid, pay["basic_salary"], pay["allowances"], pay["gross_pay"],
                              pay["tax"], pay["pension"], pay["other_deduction"], pay["net_pay"]))
                    conn.commit()
                    st.success(f"Payroll processed for {sm}/{sy}!")
                    st.balloons()
                    # Auto-notify payroll processed
                    rules = pd.read_sql("SELECT * FROM alert_rules WHERE rule_type='payroll_processed' AND enabled=1", conn)
                    if not rules.empty:
                        plain = f"Payroll processed for {sm}/{sy}.\nTotal Net Pay: ZMW {total_net:,.2f}\nEmployees: {len(preview[preview['status']=='Ready'])}"
                        html  = build_html_email(f"Payroll Processed — {sm}/{sy}", [
                            ("Period", f"{sm}/{sy}"),
                            ("Total Net Pay", f"ZMW {total_net:,.2f}"),
                            ("Employees Processed", str(len(preview[preview["status"]=="Ready"]))),
                            ("Processed On", datetime.now().strftime("%d %b %Y %H:%M"))
                        ], "Payroll has been successfully processed.")
                        ok, msg = send_email(f"Payroll Processed: {sm}/{sy}", plain, html_body=html)
                        if ok:
                            st.info("📧 Payroll notification email sent.")
                    if "payroll_preview" in st.session_state:
                        del st.session_state.payroll_preview
                except Exception as e:
                    st.error(f"Error processing payroll: {e}")
        except Exception as e:
            st.error(f"Error loading payroll data: {e}")

    with tab3:
        st.subheader("Payroll Run History")
        try:
            runs = pd.read_sql("""
                SELECT id, period_year || '-' || printf('%02d', period_month) AS period,
                       run_date, status, notes
                FROM payroll_runs ORDER BY period_year DESC, period_month DESC
            """, conn)
            st.dataframe(runs, use_container_width=True)
            if not runs.empty:
                col1, col2 = st.columns([4,1])
                with col2:
                    excel_file = export_to_excel({"Payroll History": runs}, "payroll_history")
                    st.download_button("📥 Export to Excel", excel_file,
                                       f"payroll_history_{datetime.now().strftime('%Y%m%d')}.xlsx",
                                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                view_run = st.selectbox("View details of run", runs["id"],
                                        format_func=lambda x: runs[runs["id"]==x]["period"].values[0] if x else "—")
                if view_run:
                    details = pd.read_sql("""
                        SELECT e.name, p.basic_salary, p.gross_pay, p.net_pay, p.status
                        FROM payroll_payments p
                        JOIN employees e ON p.employee_id = e.id
                        WHERE p.run_id = ?
                    """, conn, params=[view_run])
                    st.dataframe(details.style.format({
                        "basic_salary":"ZMW {:,.2f}","gross_pay":"ZMW {:,.2f}","net_pay":"ZMW {:,.2f}"
                    }), use_container_width=True)
            else:
                st.info("No payroll runs found.")
        except Exception as e:
            st.error(f"Error loading payroll history: {e}")

    with tab4:
        st.subheader("Generate Payslips")
        try:
            runs = pd.read_sql("""
                SELECT id, period_year || '-' || printf('%02d', period_month) AS period
                FROM payroll_runs ORDER BY period_year DESC, period_month DESC
            """, conn)
            if runs.empty:
                st.info("No payroll runs available.")
            else:
                run_id = st.selectbox("Select Payroll Run", runs["id"],
                                      format_func=lambda x: runs[runs["id"]==x]["period"].values[0] if x else "—")
                if run_id:
                    payslips = pd.read_sql("""
                        SELECT e.name, e.position, e.department,
                               p.basic_salary, p.allowances, p.gross_pay,
                               p.tax, p.pension, p.other_deduction, p.net_pay,
                               pr.period_year || '-' || printf('%02d', pr.period_month) AS period
                        FROM payroll_payments p
                        JOIN employees e ON p.employee_id = e.id
                        JOIN payroll_runs pr ON p.run_id = pr.id
                        WHERE p.run_id = ?
                    """, conn, params=[run_id])
                    if payslips.empty:
                        st.warning("No payslips found for this run.")
                    else:
                        period_info  = payslips.iloc[0]["period"]
                        emp_choice   = st.selectbox("Employee Payslip", payslips["name"])
                        slip         = payslips[payslips["name"] == emp_choice].iloc[0]
                        company_name = get_setting("company_name", "Kaunda HRMS")

                        st.markdown(f"""
                        **{company_name} — Payslip {slip['period']}**  
                        **{slip['name']}** — {slip['position']} | {slip['department']}  

                        **Earnings**  
                        Basic Salary: ZMW {slip['basic_salary']:,.2f}  
                        Allowances:   ZMW {slip['allowances']:,.2f}  
                        **Gross Pay**: ZMW **{slip['gross_pay']:,.2f}**

                        **Deductions**  
                        PAYE/Tax:     ZMW {slip['tax']:,.2f}  
                        Pension:      ZMW {slip['pension']:,.2f}  
                        Other:        ZMW {slip['other_deduction']:,.2f}  

                        **Net Pay**: ZMW **{slip['net_pay']:,.2f}**
                        """)
                        col1, col2 = st.columns(2)
                        with col1:
                            excel_file = export_to_excel({"Payslips": payslips}, f"payslips_{period_info}")
                            st.download_button("📥 Export All to Excel", excel_file,
                                               f"payslips_all_{period_info}.xlsx",
                                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                        with col2:
                            individual_slip = payslips[payslips["name"] == emp_choice]
                            excel_file = export_to_excel({"Payslip": individual_slip}, f"payslip_{emp_choice}_{period_info}")
                            st.download_button("📥 Export Individual Payslip", excel_file,
                                               f"payslip_{emp_choice}_{period_info}.xlsx",
                                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        except Exception as e:
            st.error(f"Error generating payslips: {e}")


# ============================================================
# ====================== ALERTS DASHBOARD ====================
# ============================================================
elif menu == "🚨 Alerts Dashboard":
    st.header("🚨 Alerts Dashboard")

    employees = get_employees()
    today = get_today()

    col1, col2, col3 = st.columns(3)

    # ---- Contract Expiry Alerts ----
    with col1:
        st.subheader("📄 Contract Expiry")
        threshold = int(get_setting("contract_alert_days","30"))
        if employees.empty:
            st.info("No employee data.")
        else:
            expiring = []
            for _, emp in employees.iterrows():
                if emp["contract_type"] in ["Fixed-Term","Contract","Internship","Probation"] and emp.get("hire_date"):
                    try:
                        hire = datetime.strptime(str(emp["hire_date"]), "%Y-%m-%d").date()
                        days_employed = (today - hire).days
                        if emp["contract_type"] == "Probation" and days_employed >= (180 - threshold):
                            expiring.append({"Name": emp["name"], "Type": emp["contract_type"],
                                             "Days Employed": days_employed})
                        elif emp["contract_type"] in ["Fixed-Term","Contract","Internship"] and days_employed >= (365 - threshold):
                            expiring.append({"Name": emp["name"], "Type": emp["contract_type"],
                                             "Days Employed": days_employed})
                    except:
                        pass
            if expiring:
                st.warning(f"{len(expiring)} contract(s) expiring soon!")
                st.dataframe(pd.DataFrame(expiring), use_container_width=True, hide_index=True)
            else:
                st.success("✅ No contracts expiring soon.")

    # ---- Missing Payroll Settings ----
    with col2:
        st.subheader("💰 Missing Salary Settings")
        if not employees.empty:
            missing = []
            for _, emp in employees.iterrows():
                sett = pd.read_sql("SELECT * FROM payroll_settings WHERE employee_id=?", conn, params=[emp["id"]])
                if sett.empty:
                    missing.append({"Name": emp["name"], "Department": emp["department"]})
            if missing:
                st.warning(f"{len(missing)} employee(s) have no salary settings!")
                st.dataframe(pd.DataFrame(missing), use_container_width=True, hide_index=True)
            else:
                st.success("✅ All employees have salary settings.")

    # ---- Inactive Employees ----
    with col3:
        st.subheader("⚠️ Non-Active Employees")
        if not employees.empty:
            non_active = employees[employees["status"] != "active"][["name","department","status"]]
            if not non_active.empty:
                st.warning(f"{len(non_active)} non-active employee(s)")
                st.dataframe(non_active, use_container_width=True, hide_index=True)
            else:
                st.success("✅ All employees are active.")

    st.divider()
    st.subheader("📧 Send Alert Email Now")
    alert_options = ["Contract Expiry Summary", "Missing Salary Settings", "Payroll Status", "Custom Alert"]
    alert_type    = st.selectbox("Alert Type", alert_options)

    if alert_type == "Custom Alert":
        custom_subject = st.text_input("Email Subject")
        custom_body    = st.text_area("Email Body", height=120)
        if st.button("📤 Send Custom Alert"):
            if custom_subject and custom_body:
                ok, msg = send_email(custom_subject, custom_body)
                st.success(msg) if ok else st.error(msg)
            else:
                st.warning("Please fill in subject and body.")
    else:
        if st.button(f"📤 Send {alert_type} Email"):
            if alert_type == "Contract Expiry Summary":
                body = f"Contract Expiry Alert — {today}\n\nEmployees with expiring/near-expiry contracts:\n"
                for item in expiring:
                    body += f"  - {item['Name']} ({item['Type']}) — {item['Days Employed']} days employed\n"
                if not expiring:
                    body += "  No expiring contracts at this time.\n"
                html = build_html_email("Contract Expiry Alert", [(e["Name"], f"{e['Type']} — {e['Days Employed']} days") for e in expiring] or [("Status","No expiring contracts")])
            elif alert_type == "Missing Salary Settings":
                body = f"Missing Salary Settings — {today}\n\n"
                body += "\n".join([f"  - {m['Name']} ({m['Department']})" for m in missing]) if missing else "  All employees have salary settings."
                html = build_html_email("Missing Salary Settings", [(m["Name"], m["Department"]) for m in missing] or [("Status","All employees have salary settings")])
            elif alert_type == "Payroll Status":
                runs = pd.read_sql("SELECT * FROM payroll_runs ORDER BY id DESC LIMIT 3", conn)
                body = f"Payroll Status Report — {today}\n\nRecent Runs:\n"
                for _, r in runs.iterrows():
                    body += f"  - {r['period_year']}-{r['period_month']:02d}: {r['status']}\n"
                html = build_html_email("Payroll Status", [(f"{r['period_year']}-{r['period_month']:02d}", r['status']) for _, r in runs.iterrows()])
            ok, msg = send_email(f"HR Alert: {alert_type}", body, html_body=html)
            st.success(msg) if ok else st.error(msg)


# ============================================================
# ====================== NOTIFICATIONS =======================
# ============================================================
elif menu == "📧 Notifications":
    st.header("📧 Notifications Centre")

    tab_send, tab_rules, tab_log = st.tabs(["✉️ Send Notification", "⚙️ Alert Rules", "📋 Notification Log"])

    with tab_send:
        st.subheader("Send a Notification Email")
        employees = get_employees()
        notif_type = st.radio("Recipient", ["Admin Email", "Specific Employee", "All Active Employees"], horizontal=True)

        with st.form("notification_form"):
            subject = st.text_input("Subject *", placeholder="e.g. Monthly Payroll Reminder")
            message = st.text_area("Message *", height=150, placeholder="Write your notification message here...")

            if notif_type == "Specific Employee":
                emp_sel = st.selectbox("Select Employee", employees["name"] if not employees.empty else ["No employees"])
            else:
                emp_sel = None

            include_html = st.checkbox("Send as formatted HTML email", value=True)
            submitted = st.form_submit_button("📤 Send Notification", use_container_width=True)

            if submitted:
                if not subject or not message:
                    st.error("Subject and message are required.")
                else:
                    if notif_type == "Admin Email":
                        recipients = [get_setting("admin_email","")]
                    elif notif_type == "Specific Employee" and emp_sel and not employees.empty:
                        emp_email = employees[employees["name"] == emp_sel]["email"].values
                        recipients = [emp_email[0]] if len(emp_email) > 0 and emp_email[0] else []
                        if not recipients:
                            st.error(f"No email address found for {emp_sel}")
                            recipients = []
                    else:
                        active_emails = employees[employees["status"]=="active"]["email"].dropna().tolist()
                        recipients = [e for e in active_emails if e]

                    sent, failed = 0, 0
                    for recipient in recipients:
                        html_body = build_html_email(subject, [("Message", message)]) if include_html else None
                        ok, msg   = send_email(subject, message, recipient=recipient, html_body=html_body)
                        if ok: sent += 1
                        else:  failed += 1

                    if sent > 0:
                        st.success(f"✅ Notification sent to {sent} recipient(s).")
                    if failed > 0:
                        st.error(f"❌ Failed to send to {failed} recipient(s). Check email settings.")

    with tab_rules:
        st.subheader("⚙️ Automated Alert Rules")
        rules = pd.read_sql("SELECT * FROM alert_rules", conn)
        st.info("These rules trigger automatic email notifications when specific events occur in the system.")

        for _, rule in rules.iterrows():
            col1, col2, col3 = st.columns([3,1,1])
            with col1:
                st.write(f"**{rule['rule_name']}**  \n`{rule['rule_type']}`")
            with col2:
                if rule["threshold_days"] > 0:
                    st.write(f"⏰ {rule['threshold_days']} days before")
            with col3:
                enabled_label = "✅ Enabled" if rule["enabled"] else "❌ Disabled"
                if st.button(enabled_label, key=f"toggle_{rule['id']}"):
                    new_val = 0 if rule["enabled"] else 1
                    cursor.execute("UPDATE alert_rules SET enabled=? WHERE id=?", (new_val, rule["id"]))
                    conn.commit()
                    st.rerun()

        st.divider()
        st.subheader("Add Custom Alert Rule")
        with st.form("add_rule_form"):
            r1, r2, r3 = st.columns(3)
            with r1:
                new_rule_name = st.text_input("Rule Name", placeholder="e.g. Leave Request Alert")
            with r2:
                new_rule_type = st.text_input("Rule Type Key", placeholder="e.g. leave_request")
            with r3:
                new_threshold = st.number_input("Threshold Days", min_value=0, max_value=365, value=0)
            if st.form_submit_button("➕ Add Rule"):
                if new_rule_name and new_rule_type:
                    cursor.execute("INSERT INTO alert_rules (rule_name, rule_type, threshold_days, enabled) VALUES (?,?,?,1)",
                                   (new_rule_name, new_rule_type, new_threshold))
                    conn.commit()
                    st.success(f"Rule '{new_rule_name}' added.")
                    st.rerun()
                else:
                    st.error("Rule name and type are required.")

    with tab_log:
        st.subheader("📋 Email Notification Log")
        try:
            log = pd.read_sql("SELECT id, sent_at, subject, recipient, status FROM notification_log ORDER BY id DESC LIMIT 100", conn)
            if log.empty:
                st.info("No notifications sent yet.")
            else:
                st.dataframe(log, use_container_width=True, hide_index=True)
                if st.button("🗑️ Clear Log"):
                    cursor.execute("DELETE FROM notification_log")
                    conn.commit()
                    st.success("Log cleared.")
                    st.rerun()
        except Exception as e:
            st.error(f"Error loading log: {e}")


# ============================================================
# ====================== REPORTS =============================
# ============================================================
elif menu == "📊 Reports":
    st.header("📊 Reports")
    employees = get_employees()
    if not employees.empty:
        col1, col2, col3, col4 = st.columns(4)
        col1.metric("Total Employees", len(employees))
        col2.metric("Active", len(employees[employees["status"]=="active"]))
        col3.metric("Departments", employees["department"].nunique())
        col4.metric("Contract Types", employees["contract_type"].nunique())
        st.subheader("Department Summary")
        dept_summary = employees.groupby("department").agg(
            Total=("id","count"),
            Active=("status", lambda x: (x=="active").sum())
        ).reset_index()
        st.dataframe(dept_summary, use_container_width=True)
        st.subheader("Contract Type Breakdown")
        contract_summary = employees["contract_type"].value_counts().reset_index()
        contract_summary.columns = ["Contract Type","Count"]
        st.dataframe(contract_summary, use_container_width=True)
        st.subheader("Payroll Summary")
        try:
            payroll_summary = pd.read_sql("""
                SELECT pr.period_year || '-' || printf('%02d', pr.period_month) AS period,
                       COUNT(pp.id) AS employees_paid,
                       SUM(pp.net_pay) AS total_net_pay,
                       pr.status
                FROM payroll_runs pr
                LEFT JOIN payroll_payments pp ON pr.id = pp.run_id
                GROUP BY pr.id ORDER BY pr.period_year DESC, pr.period_month DESC
            """, conn)
            if not payroll_summary.empty:
                st.dataframe(payroll_summary.style.format({"total_net_pay":"ZMW {:,.2f}"}), use_container_width=True)
        except:
            pass
    else:
        st.info("No employee data available yet.")


# ============================================================
# ====================== ATTENDANCE ==========================
# ============================================================
elif menu == "📅 Attendance":
    st.header("📅 Attendance")
    st.info("Attendance module — add your existing implementation here.")


# ============================================================
# ======================== SETTINGS ==========================
# ============================================================
elif menu == "⚙️ Settings":
    st.header("⚙️ System Settings")

    tab_admin, tab_company, tab_email, tab_payroll_cfg, tab_security = st.tabs([
        "🔐 Admin Credentials",
        "🏢 Company Info",
        "📧 Email Configuration",
        "💰 Payroll Defaults",
        "🛡️ Security & Session"
    ])

    # ── TAB 1: Admin Credentials ──────────────────────────────
    with tab_admin:
        st.subheader("🔐 Change Admin Login Credentials")
        st.warning("⚠️ Changing these credentials will take effect on next login.")

        with st.form("admin_cred_form"):
            current_user = get_setting("admin_username","admin")
            current_pass = get_setting("admin_password","admin123")

            st.markdown("#### Current Credentials")
            c1, c2 = st.columns(2)
            with c1:
                st.info(f"Current Username: **{current_user}**")
            with c2:
                st.info("Current Password: **••••••••**")

            st.divider()
            st.markdown("#### Update Credentials")

            new_username   = st.text_input("New Username", placeholder="Enter new username")
            new_password   = st.text_input("New Password", type="password", placeholder="Enter new password")
            confirm_pass   = st.text_input("Confirm New Password", type="password", placeholder="Re-enter new password")
            verify_current = st.text_input("Current Password (to confirm change)", type="password", placeholder="Enter current password to authorise")

            if st.form_submit_button("💾 Update Credentials", use_container_width=True):
                if verify_current != current_pass:
                    st.error("❌ Current password is incorrect.")
                elif not new_username and not new_password:
                    st.error("Please enter at least one field to update.")
                elif new_password and new_password != confirm_pass:
                    st.error("❌ New passwords do not match.")
                elif new_password and len(new_password) < 6:
                    st.error("Password must be at least 6 characters.")
                else:
                    if new_username:
                        save_setting("admin_username", new_username)
                    if new_password:
                        save_setting("admin_password", new_password)
                    st.success("✅ Credentials updated successfully. Please log in again with new credentials.")
                    # Force re-login
                    st.session_state.logged_in = False
                    st.session_state.username  = None
                    st.rerun()

        st.divider()
        st.subheader("Add Additional Admin Users")
        st.info("Multi-user support can be added here in a future update. Currently one admin account is supported.")

    # ── TAB 2: Company Information ────────────────────────────
    with tab_company:
        st.subheader("🏢 Company Information")
        with st.form("company_form"):
            company_name    = st.text_input("Company Name", value=get_setting("company_name","Kaunda HRMS"))
            company_address = st.text_area("Company Address", value=get_setting("company_address","Lusaka, Zambia"), height=80)
            company_phone   = st.text_input("Company Phone", value=get_setting("company_phone",""))
            company_email   = st.text_input("Company Email", value=get_setting("company_email",""))
            company_website = st.text_input("Website", value=get_setting("company_website",""))
            company_tpin    = st.text_input("TPIN / Tax Registration No.", value=get_setting("company_tpin",""))
            company_napsa   = st.text_input("NAPSA Registration No.", value=get_setting("company_napsa",""))
            company_currency= st.selectbox("Default Currency", ["ZMW","USD","ZAR","EUR","GBP"],
                                           index=["ZMW","USD","ZAR","EUR","GBP"].index(get_setting("default_currency","ZMW")))
            if st.form_submit_button("💾 Save Company Info", use_container_width=True):
                for key, val in [
                    ("company_name", company_name), ("company_address", company_address),
                    ("company_phone", company_phone), ("company_email", company_email),
                    ("company_website", company_website), ("company_tpin", company_tpin),
                    ("company_napsa", company_napsa), ("default_currency", company_currency)
                ]:
                    save_setting(key, val)
                st.success("✅ Company information saved.")

    # ── TAB 3: Email Configuration ────────────────────────────
    with tab_email:
        st.subheader("📧 Email / SMTP Configuration")
        st.info("Configure your email server to enable automated alerts and notifications.")

        with st.form("email_config_form"):
            col1, col2 = st.columns(2)
            with col1:
                smtp_host = st.text_input("SMTP Host", value=get_setting("smtp_host","smtp.gmail.com"),
                                          placeholder="e.g. smtp.gmail.com")
                smtp_port = st.selectbox("SMTP Port", ["587","465","25"],
                                         index=["587","465","25"].index(get_setting("smtp_port","587")))
                smtp_user = st.text_input("Email / Username", value=get_setting("smtp_user",""),
                                          placeholder="e.g. yourname@gmail.com")
            with col2:
                smtp_pass   = st.text_input("Email Password / App Password", type="password",
                                            value=get_setting("smtp_password",""),
                                            placeholder="Your email password or app-specific password")
                admin_email = st.text_input("Admin Notification Email (Recipient)", value=get_setting("admin_email",""),
                                            placeholder="Where to send HR alerts")

            st.markdown("---")
            st.markdown("**📌 Gmail Users:** Use an [App Password](https://myaccount.google.com/apppasswords) (not your regular password). Enable 2FA first.")
            st.markdown("**📌 Outlook/Hotmail:** Host: `smtp-mail.outlook.com`, Port: `587`")

            if st.form_submit_button("💾 Save Email Settings", use_container_width=True):
                for key, val in [
                    ("smtp_host", smtp_host), ("smtp_port", smtp_port),
                    ("smtp_user", smtp_user), ("smtp_password", smtp_pass),
                    ("admin_email", admin_email)
                ]:
                    save_setting(key, val)
                st.success("✅ Email settings saved.")

        st.divider()
        st.subheader("🔬 Test Email Connection")
        test_recipient = st.text_input("Send test email to", value=get_setting("admin_email",""),
                                       placeholder="e.g. youremail@gmail.com")
        if st.button("📤 Send Test Email"):
            if not test_recipient:
                st.error("Enter a recipient email address.")
            else:
                body = f"This is a test email from Kaunda HRMS.\nSent at: {datetime.now().strftime('%d %b %Y %H:%M')}\nSystem is configured correctly!"
                html = build_html_email("Test Email", [
                    ("Status", "✅ Email system working"),
                    ("Sent At", datetime.now().strftime('%d %b %Y %H:%M')),
                    ("System", get_setting("company_name","Kaunda HRMS"))
                ], "Your email notifications are properly configured.")
                ok, msg = send_email("Kaunda HRMS — Test Email", body, recipient=test_recipient, html_body=html)
                if ok:
                    st.success(f"✅ {msg}")
                else:
                    st.error(f"❌ {msg}")

    # ── TAB 4: Payroll Defaults ───────────────────────────────
    with tab_payroll_cfg:
        st.subheader("💰 Default Payroll Parameters")
        st.info("These are system-wide defaults used when creating new payroll records.")
        with st.form("payroll_defaults_form"):
            col1, col2 = st.columns(2)
            with col1:
                default_tax     = st.number_input("Default PAYE Tax Rate (%)", value=float(get_setting("default_tax_rate","30")),
                                                  min_value=0.0, max_value=60.0, step=0.5)
                default_pension = st.number_input("Default Pension Rate (%)", value=float(get_setting("default_pension_rate","5")),
                                                  min_value=0.0, max_value=20.0, step=0.5)
            with col2:
                default_napsa_emp  = st.number_input("NAPSA Employee Contribution (%)", value=float(get_setting("napsa_employee","5")),
                                                     min_value=0.0, max_value=10.0, step=0.5)
                default_napsa_empr = st.number_input("NAPSA Employer Contribution (%)", value=float(get_setting("napsa_employer","5")),
                                                     min_value=0.0, max_value=10.0, step=0.5)
            contract_alert_days = st.number_input("Contract Expiry Alert Threshold (days)",
                                                   value=int(get_setting("contract_alert_days","30")),
                                                   min_value=1, max_value=180, step=1,
                                                   help="Alert when a contract is within X days of expiry")
            if st.form_submit_button("💾 Save Payroll Defaults", use_container_width=True):
                for key, val in [
                    ("default_tax_rate", str(default_tax)), ("default_pension_rate", str(default_pension)),
                    ("napsa_employee", str(default_napsa_emp)), ("napsa_employer", str(default_napsa_empr)),
                    ("contract_alert_days", str(contract_alert_days))
                ]:
                    save_setting(key, val)
                st.success("✅ Payroll defaults saved.")

    # ── TAB 5: Security & Session ─────────────────────────────
    with tab_security:
        st.subheader("🛡️ Security & Session Settings")
        with st.form("security_form"):
            auto_logout = st.selectbox("Auto Logout After Inactivity",
                                       ["Never","15 minutes","30 minutes","1 hour","2 hours"],
                                       index=["Never","15 minutes","30 minutes","1 hour","2 hours"].index(get_setting("auto_logout","Never")))
            require_strong_pass = st.checkbox("Require Strong Passwords (min 8 chars, mixed case)", value=get_setting("strong_password","0")=="1")
            login_attempts      = st.number_input("Max Failed Login Attempts Before Lockout",
                                                   value=int(get_setting("max_login_attempts","5")), min_value=3, max_value=10)
            session_log_enabled = st.checkbox("Enable Session Activity Logging", value=get_setting("session_logging","0")=="1")
            if st.form_submit_button("💾 Save Security Settings", use_container_width=True):
                for key, val in [
                    ("auto_logout", auto_logout),
                    ("strong_password", "1" if require_strong_pass else "0"),
                    ("max_login_attempts", str(login_attempts)),
                    ("session_logging", "1" if session_log_enabled else "0")
                ]:
                    save_setting(key, val)
                st.success("✅ Security settings saved.")

        st.divider()
        st.subheader("System Information")
        col1, col2 = st.columns(2)
        with col1:
            emp_count = pd.read_sql("SELECT COUNT(*) AS c FROM employees", conn)["c"].iloc[0]
            run_count = pd.read_sql("SELECT COUNT(*) AS c FROM payroll_runs", conn)["c"].iloc[0]
            log_count = pd.read_sql("SELECT COUNT(*) AS c FROM notification_log", conn)["c"].iloc[0]
            st.metric("Total Employees", emp_count)
            st.metric("Payroll Runs", run_count)
            st.metric("Notifications Sent", log_count)
        with col2:
            st.metric("Company", get_setting("company_name","Kaunda HRMS"))
            st.metric("Admin User", get_setting("admin_username","admin"))
            st.metric("DB File", "hr_system.db")

        st.divider()
        if st.button("🔄 Force Logout (end current session)", type="secondary"):
            for k in ["logged_in","user_role","username"]:
                st.session_state[k] = None if k != "logged_in" else False
            st.rerun()


# ====================== FOOTER ======================
st.sidebar.divider()
st.sidebar.caption(f"🏢 {get_setting('company_name','Kaunda HRMS')}")
st.sidebar.caption("Data in hr_system.db")
st.sidebar.caption(f"🔐 Logged in as: {st.session_state.username.upper()}")