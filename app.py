import os
import shutil
import json
import sqlite3
import calendar
from flask import Flask, render_template, request, redirect, session, flash, jsonify, send_file
from datetime import date, datetime
from io import BytesIO
import xlsxwriter
from werkzeug.security import generate_password_hash, check_password_hash

app = Flask(__name__)
app.secret_key = "super_secret_school_key_change_me_later"

# ==========================================
# CUSTOM TEMPLATE FILTERS
# ==========================================

@app.template_filter('strftime')
def _jinja2_filter_datetime(dt, fmt=None):
    if dt is None:
        return ''
    if fmt is None:
        fmt = '%A, %d %B %Y'
    return dt.strftime(fmt)

@app.template_filter('format_number')
def format_number(value):
    try:
        return f"{int(value):,}"
    except:
        return value

# ==========================================
# CONTEXT PROCESSOR
# ==========================================

@app.context_processor
def inject_now():
    return {'now': datetime.now()}

# ==========================================
# DATABASE FUNCTIONS
# ==========================================

DATABASE_FOLDER = "database"
DATABASE_FILE = os.path.join(DATABASE_FOLDER, "school.db")

def get_connection():
    if not os.path.exists(DATABASE_FOLDER):
        os.makedirs(DATABASE_FOLDER)
    conn = sqlite3.connect(DATABASE_FILE)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn

def parse_months(payment):
    """Helper function to safely parse months_paid JSON"""
    if not payment["months_paid"]:
        return [payment["month"]]
    try:
        parsed = json.loads(payment["months_paid"])
        return parsed if isinstance(parsed, list) else [str(parsed)]
    except (json.JSONDecodeError, TypeError):
        return [payment["month"]]

def create_tables():
    conn = get_connection()
    cursor = conn.cursor()

    # Users Table
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS users(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        username TEXT UNIQUE,
        password_hash TEXT
    )
    """)

    # Students Table
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS students(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        admission_no TEXT UNIQUE,
        name TEXT NOT NULL,
        father_name TEXT,
        class_name TEXT,
        section TEXT,
        roll_no TEXT,
        phone TEXT,
        address TEXT,
        monthly_fee INTEGER DEFAULT 0,
        admission_date TEXT,
        status TEXT DEFAULT 'Active'
    )
    """)

    # Payments Table
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS payments(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        receipt_no TEXT,
        student_id INTEGER,
        payment_date TEXT,
        month TEXT,
        year INTEGER,
        fee_amount INTEGER,
        base_amount REAL DEFAULT 0,
        paid_amount INTEGER,
        remaining INTEGER,
        remarks TEXT,
        months_paid TEXT,
        registration_fee REAL DEFAULT 0,
        late_fee REAL DEFAULT 0,
        other_charges REAL DEFAULT 0,
        discount REAL DEFAULT 0,
        discount_reason TEXT,
        payment_notes TEXT,
        payment_mode TEXT DEFAULT 'Cash',
        FOREIGN KEY(student_id) REFERENCES students(id) ON DELETE CASCADE
    )
    """)

    # Check if new columns exist in payments and add them if missing
    try:
        cursor.execute("SELECT payment_mode FROM payments LIMIT 1")
    except sqlite3.OperationalError:
        columns_to_add = [
            ("months_paid", "TEXT"),
            ("base_amount", "REAL DEFAULT 0"),
            ("payment_mode", "TEXT DEFAULT 'Cash'")
        ]
        for col_name, col_type in columns_to_add:
            try:
                cursor.execute(f"ALTER TABLE payments ADD COLUMN {col_name} {col_type}")
            except sqlite3.OperationalError:
                pass 

    # Attendance Table
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS attendance(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        student_id INTEGER,
        attendance_date TEXT,
        status TEXT,
        FOREIGN KEY(student_id) REFERENCES students(id) ON DELETE CASCADE,
        UNIQUE(student_id, attendance_date)
    )
    """)

    # Teachers Table
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS teachers(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        teacher_id TEXT UNIQUE,
        name TEXT NOT NULL,
        phone TEXT,
        email TEXT,
        designation TEXT,
        monthly_salary INTEGER DEFAULT 0,
        joining_date TEXT,
        status TEXT DEFAULT 'Active'
    )
    """)

    # Salaries Table
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS salaries(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        teacher_id INTEGER,
        payment_date TEXT,
        month TEXT,
        year INTEGER,
        amount_paid INTEGER,
        remarks TEXT,
        FOREIGN KEY(teacher_id) REFERENCES teachers(id) ON DELETE CASCADE
    )
    """)

    # Fee Submitted Records Table
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS fee_submitted_records(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        amount INTEGER NOT NULL,
        paying_date TEXT NOT NULL,
        paid_to TEXT NOT NULL,
        receiver_name TEXT,
        receiver_details TEXT
    )
    """)

    # Tuition Students Table
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS tuition_students(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT NOT NULL,
        monthly_fee INTEGER DEFAULT 0,
        student_count INTEGER DEFAULT 1,
        has_siblings TEXT DEFAULT 'No',
        sibling_names TEXT,
        joining_date TEXT,
        start_date INTEGER DEFAULT 1,
        last_paid_month TEXT DEFAULT '',
        balance_due REAL DEFAULT 0
    )
    """)
    
    # Ensure new columns exist for older tuition databases
    try:
        cursor.execute("SELECT start_date FROM tuition_students LIMIT 1")
    except sqlite3.OperationalError:
        cursor.execute("ALTER TABLE tuition_students ADD COLUMN start_date INTEGER DEFAULT 1")
        cursor.execute("ALTER TABLE tuition_students ADD COLUMN last_paid_month TEXT DEFAULT ''")
        
    try:
        cursor.execute("SELECT balance_due FROM tuition_students LIMIT 1")
    except sqlite3.OperationalError:
        cursor.execute("ALTER TABLE tuition_students ADD COLUMN balance_due REAL DEFAULT 0")

    # Seed default admin user if no users exist
    cursor.execute("SELECT COUNT(*) FROM users")
    if cursor.fetchone()[0] == 0:
        cursor.execute(
            "INSERT INTO users (username, password_hash) VALUES (?, ?)",
            ("Hasnain Ali", generate_password_hash("Hasnainali478@!"))
        )

    conn.commit()
    conn.close()
    print("✅ Database created successfully!")

# Create tables
try:
    create_tables()
except Exception as e:
    print(f"Error creating tables: {e}")

# ==========================================
# HOME ROUTE
# ==========================================
@app.route("/")
def home():
    if not session.get("logged_in"):
        return redirect("/login")

    try:
        conn = get_connection()
        current_month_dt = datetime.now().strftime('%B')
        current_year_dt = datetime.now().year
        
        selected_months = request.args.getlist('month')
        if not selected_months:
            selected_months = [current_month_dt]
            
        selected_year = request.args.get('year', str(current_year_dt))
        
        students = conn.execute("SELECT * FROM students ORDER BY id ASC").fetchall()
        
        sum_monthly_fee = conn.execute("SELECT SUM(monthly_fee) FROM students WHERE status='Active'").fetchone()[0] or 0
        total_expected_fee = sum_monthly_fee * len(selected_months)
        
        # FIX: Calculate Office/Online Payments correctly by searching the JSON months_paid array
        like_clauses = []
        like_params = []
        for m in selected_months:
            like_clauses.append("months_paid LIKE ?")
            like_params.append(f'%"{m}"%')
        like_sql = " OR ".join(like_clauses)
        
        office_online_payments = conn.execute(
            f"SELECT SUM(paid_amount) FROM payments WHERE payment_mode IN ('Office', 'Online') AND ({like_sql}) AND year=?",
            (*like_params, int(selected_year))
        ).fetchone()[0] or 0
        
        # FIX: Calculate Total Fee Submitted (FTP) correctly using LIKE for the date string
        total_submitted = 0
        for m in selected_months:
            month_num = str(list(calendar.month_name).index(m)).zfill(2)
            res = conn.execute(
                "SELECT SUM(amount) FROM fee_submitted_records WHERE paying_date LIKE ?",
                (f"{selected_year}-{month_num}-%",)
            ).fetchone()[0] or 0
            total_submitted += res
        
        enhanced_students = []
        total_pending_balance = 0
        
        for s in students:
            student_dict = dict(s)
            payments = conn.execute("SELECT * FROM payments WHERE student_id = ? ORDER BY id DESC", (s["id"],)).fetchall()
            
            # Calculate true cumulative remaining balance
            total_charged = 0
            total_paid = 0
            for p in payments:
                if p["month"] == 'Additional Charge':
                    total_charged += p["fee_amount"] or 0
                else:
                    total_charged += (p["base_amount"] or 0) + (p["registration_fee"] or 0) + (p["late_fee"] or 0) + (p["other_charges"] or 0) - (p["discount"] or 0)
                total_paid += p["paid_amount"] or 0
            total_dues_from_payments = max(0, total_charged - total_paid)
            
            has_any_payment = len(payments) > 0
            monthly_fee = s["monthly_fee"] or 0
            
            # NEW: Get Additional Charges for this student
            add_charges_data = conn.execute("SELECT remarks, fee_amount FROM payments WHERE student_id=? AND month='Additional Charge'", (s["id"],)).fetchall()
            total_add_charge = sum(c['fee_amount'] or 0 for c in add_charges_data)
            add_reasons = ", ".join([c['remarks'] for c in add_charges_data])
            student_dict["additional_charge"] = total_add_charge
            student_dict["additional_reasons"] = add_reasons if add_reasons else ""
            
            found_selected_months = set()
            for p in payments:
                months_list = parse_months(p)
                if int(p["year"]) == int(selected_year):
                    for m in months_list:
                        if m in selected_months:
                            found_selected_months.add(m)
            
            paid_months_count = len(found_selected_months)
            unpaid_months_count = len(selected_months) - paid_months_count
            
            if not has_any_payment and monthly_fee > 0:
                actual_due = monthly_fee * len(selected_months)
            elif unpaid_months_count > 0 and monthly_fee > 0:
                actual_due = total_dues_from_payments + (unpaid_months_count * monthly_fee)
            else:
                actual_due = total_dues_from_payments
            
            total_pending_balance += actual_due
            
            if not monthly_fee or monthly_fee == 0:
                fee_status = "no_fee"
            elif not has_any_payment:
                fee_status = "pending"
            elif unpaid_months_count == 0 and total_dues_from_payments == 0:
                fee_status = "paid"
            elif paid_months_count > 0 and (unpaid_months_count > 0 or total_dues_from_payments > 0):
                fee_status = "partial"
            elif total_dues_from_payments > 0 and paid_months_count == 0:
                fee_status = "overdue"
            else:
                fee_status = "paid"
            
            student_dict["fee_status"] = fee_status
            student_dict["total_dues"] = actual_due
            enhanced_students.append(student_dict)
        
        conn.close()

        return render_template(
            "index.html",
            students=enhanced_students,
            total_students=len(students),
            total_expected_fee=total_expected_fee,
            office_online_payments=office_online_payments,
            total_submitted=total_submitted,
            pending_fee=total_pending_balance,
            selected_months=selected_months,
            selected_year=selected_year,
            current_year=current_year_dt
        )
    except Exception as e:
        flash(f"Error: {str(e)}", "danger")
        return render_template(
            "index.html", 
            students=[], 
            total_students=0, 
            total_expected_fee=0, 
            office_online_payments=0, 
            total_submitted=0, 
            pending_fee=0,
            selected_months=[current_month_dt],
            selected_year=current_year_dt,
            current_year=current_year_dt
        )

# ==========================================
# ADD ADDITIONAL CHARGE
# ==========================================
@app.route("/add_additional_charge", methods=["POST"])
def add_additional_charge():
    if not session.get("logged_in"):
        return redirect("/login")
    
    try:
        amount = float(request.form.get("amount", 0))
        reason = request.form.get("reason", "Additional Charge")
        apply_to = request.form.get("apply_to", "single")
        
        conn = get_connection()
        receipt_no = f"CHG-{datetime.now().strftime('%Y%m%d%H%M%S')}"
        
        if apply_to == 'all':
            students = conn.execute("SELECT id FROM students WHERE status='Active'").fetchall()
            for s in students:
                conn.execute("""
                    INSERT INTO payments (receipt_no, student_id, payment_date, month, year, fee_amount, base_amount, paid_amount, remaining, remarks, payment_mode)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, (receipt_no, s["id"], str(date.today()), 'Additional Charge', 9999, amount, 0, 0, amount, reason, 'N/A'))
            flash(f"✅ Additional charge of Rs. {amount} applied to ALL active students!", "success")
        else:
            student_id = request.form.get("student_id")
            conn.execute("""
                INSERT INTO payments (receipt_no, student_id, payment_date, month, year, fee_amount, base_amount, paid_amount, remaining, remarks, payment_mode)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (receipt_no, student_id, str(date.today()), 'Additional Charge', 9999, amount, 0, 0, amount, reason, 'N/A'))
            flash(f"✅ Additional charge of Rs. {amount} added successfully!", "success")
        
        conn.commit()
    except Exception as e:
        flash(f"Error: {str(e)}", "danger")
    finally:
        conn.close()
        
    return redirect("/")

# ==========================================
# ADD STUDENT
# ==========================================
@app.route("/add_student", methods=["GET", "POST"])
def add_student():
    if not session.get("logged_in"):
        return redirect("/login")

    if request.method == "POST":
        try:
            conn = get_connection()
            conn.execute("""
                INSERT INTO students (admission_no, name, father_name, class_name, section, roll_no, phone, address, monthly_fee, admission_date)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                request.form["admission_no"],
                request.form["name"],
                request.form["father_name"],
                request.form["class_name"],
                request.form["section"],
                request.form["roll_no"],
                request.form["phone"],
                request.form["address"],
                request.form["monthly_fee"],
                str(date.today())
            ))
            conn.commit()
            conn.close()
            flash("✅ Student added successfully!", "success")
            return redirect("/")
        except Exception as e:
            flash(f"Error: {str(e)}", "danger")

    return render_template("add_student.html")

# ==========================================
# SEARCH
# ==========================================
@app.route("/search")
def search():
    if not session.get("logged_in"):
        return redirect("/login")

    keyword = request.args.get("q", "")
    try:
        conn = get_connection()
        students = conn.execute(
            "SELECT * FROM students WHERE name LIKE ? ORDER BY id ASC", 
            ('%' + keyword + '%',)
        ).fetchall()
        conn.close()
    except Exception as e:
        students = []
        flash(f"Error: {str(e)}", "danger")

    return render_template("index.html", students=students, total_students=len(students), total_expected_fee=0, office_online_payments=0, total_submitted=0, pending_fee=0, selected_months=[], selected_year=datetime.now().year, current_year=datetime.now().year)

# ==========================================
# EDIT STUDENT
# ==========================================
@app.route("/edit/<int:id>", methods=["GET", "POST"])
def edit(id):
    if not session.get("logged_in"):
        return redirect("/login")

    try:
        conn = get_connection()
        if request.method == "POST":
            conn.execute("""
                UPDATE students SET name=?, father_name=?, class_name=?, section=?, phone=?, monthly_fee=?
                WHERE id=?
            """, (
                request.form["name"],
                request.form["father_name"],
                request.form["class_name"],
                request.form["section"],
                request.form["phone"],
                request.form["monthly_fee"],
                id
            ))
            conn.commit()
            conn.close()
            flash("✅ Student updated successfully!", "success")
            return redirect("/")

        student = conn.execute("SELECT * FROM students WHERE id=?", (id,)).fetchone()
        conn.close()
        return render_template("edit_student.html", student=student)
    except Exception as e:
        flash(f"Error: {str(e)}", "danger")
        return redirect("/")

# ==========================================
# DELETE STUDENT
# ==========================================
@app.route("/delete/<int:id>")
def delete(id):
    if not session.get("logged_in"):
        return redirect("/login")

    try:
        conn = get_connection()
        conn.execute("DELETE FROM students WHERE id=?", (id,))
        conn.commit()
        conn.close()
        flash("🗑️ Student deleted successfully!", "warning")
    except Exception as e:
        flash(f"Error: {str(e)}", "danger")

    return redirect("/")

# ==========================================
# FEE COLLECTION
# ==========================================
@app.route("/fee", methods=["GET", "POST"])
def fee():
    if not session.get("logged_in"):
        return redirect("/login")

    try:
        conn = get_connection()
        students = conn.execute("SELECT * FROM students ORDER BY name").fetchall()

        if request.method == "POST":
            student_id = int(request.form.get("student_id"))
            year = int(request.form.get("year"))

            student = conn.execute("SELECT * FROM students WHERE id=?", (student_id,)).fetchone()
            if not student:
                return jsonify({"status": "error", "message": "Student not found"})

            today_day = str(date.today().day).zfill(2)
            admission_no = student["admission_no"] or str(student_id)
            
            max_id_row = conn.execute("SELECT MAX(id) FROM payments").fetchone()
            receipt_count = (max_id_row[0] or 0) + 1
            receipt_no = f"STU-{admission_no}-{today_day}-{receipt_count}"

            base_amount = float(request.form.get("base_amount", 0))
            total_amount = float(request.form.get("total_amount", 0))
            paid_amount = float(request.form.get("paid_amount", 0))

            remarks = request.form.get("remarks", "")
            payment_notes = request.form.get("payment_notes", "")
            discount = float(request.form.get("discount", 0))
            discount_reason = request.form.get("discount_reason", "")
            registration_fee = float(request.form.get("registration_fee", 0))
            late_fee = float(request.form.get("late_fee", 0))
            other_charges = float(request.form.get("other_charges", 0))
            payment_mode = request.form.get("payment_mode", "Cash")

            selected_months_json = request.form.get("selected_months_json", "[]")
            try:
                selected_months = json.loads(selected_months_json)
                if not isinstance(selected_months, list):
                    selected_months = []
            except:
                selected_months = []

            if not selected_months:
                selected_months = ["Due Payment"]

            remaining = max(0, total_amount - paid_amount)

            conn.execute("""
                INSERT INTO payments (
                    receipt_no, student_id, payment_date, month, year, 
                    fee_amount, base_amount, paid_amount, remaining, 
                    months_paid, remarks, registration_fee, late_fee, 
                    other_charges, discount, discount_reason, payment_notes, payment_mode
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                receipt_no, student_id, str(date.today()),
                selected_months[0] if len(selected_months) == 1 else "Multiple",
                year, total_amount, base_amount, paid_amount, remaining,
                json.dumps(selected_months), remarks, registration_fee, late_fee,
                other_charges, discount, discount_reason, payment_notes, payment_mode
            ))

            conn.commit()
            conn.close()

            return jsonify({"status": "success", "message": "Fee recorded", "receipt_no": receipt_no})

        conn.close()
        months = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']
        return render_template("fee.html", students=students, months=months)
    except Exception as e:
        if request.method == "POST":
            return jsonify({"status": "error", "message": str(e)})
        flash(f"Error: {str(e)}", "danger")
        return redirect("/")

# ==========================================
# GET STUDENT DUES
# ==========================================
@app.route("/get_student_dues/<int:student_id>")
def get_student_dues(student_id):
    if not session.get("logged_in"):
        return jsonify({"dues": 0})
    
    try:
        conn = get_connection()
        current_month = datetime.now().strftime('%B')
        current_year = datetime.now().year
        
        payments = conn.execute(
            "SELECT * FROM payments WHERE student_id = ? ORDER BY id DESC",
            (student_id,)
        ).fetchall()
        
        total_dues = 0
        current_month_found = False
        paid_months_list = []
        
        # Calculate true cumulative remaining balance
        total_charged = 0
        total_paid = 0
        for p in payments:
            if p["month"] == 'Additional Charge':
                total_charged += p["fee_amount"] or 0
            else:
                total_charged += (p["base_amount"] or 0) + (p["registration_fee"] or 0) + (p["late_fee"] or 0) + (p["other_charges"] or 0) - (p["discount"] or 0)
            total_paid += p["paid_amount"] or 0
        total_dues = max(0, total_charged - total_paid)
        
        # Get list of additional charges (reason and amount)
        add_charges_data = conn.execute("SELECT remarks, fee_amount FROM payments WHERE student_id=? AND month='Additional Charge'", (student_id,)).fetchall()
        additional_charges_list = [{"reason": c['remarks'] or "Additional Charge", "amount": c['fee_amount'] or 0} for c in add_charges_data]
        
        for p in payments:
            months_list = parse_months(p)
            # Lock ALL valid months that have been charged previously, regardless of remaining balance
            for m in months_list:
                if m not in ['Due Payment', 'Multiple', 'Additional Charge', '']:
                    paid_months_list.append(m)
                
            if current_month in months_list and int(p["year"]) == current_year:
                current_month_found = True
        
        conn.close()
        return jsonify({
            "dues": total_dues,
            "current_month_paid": current_month_found,
            "paid_months": list(set(paid_months_list)),
            "additional_charges_list": additional_charges_list
        })
    except Exception as e:
        return jsonify({"dues": 0, "error": str(e)})

# ==========================================
# CLEAR STUDENT PAYMENTS
# ==========================================
@app.route("/clear_student_payments/<int:student_id>", methods=["POST"])
def clear_student_payments(student_id):
    if not session.get("logged_in"):
        return jsonify({"status": "error", "message": "Unauthorized"}), 403
    
    try:
        conn = get_connection()
        student = conn.execute("SELECT id FROM students WHERE id=?", (student_id,)).fetchone()
        if not student:
            conn.close()
            return jsonify({"status": "error", "message": "Student not found"})
        
        conn.execute("DELETE FROM payments WHERE student_id=?", (student_id,))
        conn.commit()
        conn.close()
        
        return jsonify({"status": "success", "message": "All fee records cleared for this student."})
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)})
    
# ==========================================
# GET STUDENT RECEIPT DATA
# ==========================================
@app.route("/get_student_receipt_data/<int:student_id>")
def get_student_receipt_data(student_id):
    if not session.get("logged_in"):
        return jsonify({"status": "error", "message": "Unauthorized"})
    
    try:
        conn = get_connection()
        student = conn.execute("SELECT * FROM students WHERE id=?", (student_id,)).fetchone()
        
        if not student:
            return jsonify({"status": "error", "message": "Student not found"})
        
        payments = conn.execute(
            "SELECT * FROM payments WHERE student_id = ? ORDER BY id ASC", 
            (student_id,)
        ).fetchall()
        conn.close()
        
        payment_list = []
        
        grand_total_charged = 0
        grand_total_paid = 0
        grand_total_additional = 0
        additional_charges_list = []
        all_months_set = set()
        
        for p in payments:
            months_str = p["month"]
            if p["months_paid"]:
                try:
                    parsed = json.loads(p["months_paid"])
                    if isinstance(parsed, list):
                        months_str = ", ".join(parsed)
                        for m in parsed:
                            all_months_set.add(m)
                    else:
                        months_str = str(parsed)
                        all_months_set.add(str(parsed))
                except:
                    months_str = p["month"]
                    all_months_set.add(p["month"])
            else:
                months_str = p["month"]
                all_months_set.add(p["month"])
            
            if p["month"] == 'Additional Charge':
                true_charged_for_this_p = p["fee_amount"] or 0
                grand_total_additional += true_charged_for_this_p
                
                # Always add to the itemized list above the totals
                additional_charges_list.append({
                    "reason": p["remarks"] or "Additional Charge",
                    "amount": p["fee_amount"] or 0
                })
                
                # ALWAYS add to payment history table so records are kept exactly
                p_data = {
                    "payment_date": p["payment_date"],
                    "paid_amount": p["paid_amount"] or 0,
                    "remaining": p["remaining"] or 0,
                    "description": p["remarks"] or "Add. Charge",
                    "payment_mode": p["payment_mode"] if p["payment_mode"] else "N/A"
                }
                payment_list.append(p_data)
            else:
                true_charged_for_this_p = (p["base_amount"] or 0) + (p["registration_fee"] or 0) + (p["late_fee"] or 0) + (p["other_charges"] or 0) - (p["discount"] or 0)
                p_data = {
                    "payment_date": p["payment_date"],
                    "paid_amount": p["paid_amount"] or 0,
                    "remaining": p["remaining"] or 0,
                    "description": months_str,
                    "payment_mode": p["payment_mode"] if p["payment_mode"] else "Cash"
                }
                payment_list.append(p_data)
                
            grand_total_charged += true_charged_for_this_p
            grand_total_paid += p["paid_amount"] or 0
            
        all_months_str = ", ".join(sorted(list(all_months_set))) if all_months_set else "N/A"
        
        # Get the actual latest remaining balance by calculating Total Charged - Total Paid
        true_latest_remaining = max(0, grand_total_charged - grand_total_paid)
        
        return jsonify({
            "status": "success",
            "student": {
                "name": student["name"],
                "class_name": student["class_name"],
                "admission_no": student["admission_no"],
                "father_name": student["father_name"],
                "monthly_fee": student["monthly_fee"] or 0
            },
            "latest_payment": payment_list[-1] if payment_list else None,
            "current_remaining": true_latest_remaining,
            "payments": payment_list,
            "grand_total_charged": grand_total_charged,
            "grand_total_paid": grand_total_paid,
            "grand_total_additional": grand_total_additional,
            "additional_charges_list": additional_charges_list,
            "all_months_charged": all_months_str
        })
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)})

# ==========================================
# PAYMENT HISTORY
# ==========================================
@app.route("/payments")
def payments():
    if not session.get("logged_in"):
        return redirect("/login")

    try:
        conn = get_connection()
        current_month = datetime.now().strftime('%B')
        current_year = datetime.now().year

        search_query = request.args.get('search', '')
        month_filter = request.args.get('month', '')
        year_filter = request.args.get('year', '')
        status_filter = request.args.get('status', '')

        base_query = """
            SELECT p.*, s.name as student_name, s.class_name, s.father_name, s.admission_no
            FROM payments p
            JOIN students s ON p.student_id = s.id
            WHERE 1=1
        """
        params = []

        if search_query:
            base_query += " AND (s.name LIKE ? OR s.admission_no LIKE ?)"
            params.extend([f'%{search_query}%', f'%{search_query}%'])
        
        if month_filter:
            base_query += " AND p.months_paid LIKE ?"
            params.append(f'%"{month_filter}"%')
            
        if year_filter:
            base_query += " AND p.year = ?"
            params.append(int(year_filter))
            
        if status_filter == 'paid':
            base_query += " AND p.remaining = 0"
        elif status_filter == 'partial':
            base_query += " AND p.remaining > 0"

        base_query += " ORDER BY p.id DESC"

        payments_list = conn.execute(base_query, params).fetchall()

        total_paid = conn.execute("SELECT SUM(paid_amount) FROM payments").fetchone()[0] or 0
        total_due = conn.execute("SELECT SUM(remaining) FROM payments").fetchone()[0] or 0

        payment_data = []
        for payment in payments_list:
            months_list = parse_months(payment)

            payment_data.append({
                'id': payment["id"],
                'receipt_no': payment["receipt_no"],
                'student_name': payment["student_name"],
                'admission_no': payment["admission_no"],
                'month': payment["month"],
                'year': payment["year"],
                'months': months_list,
                'fee_amount': payment["fee_amount"],
                'paid_amount': payment["paid_amount"],
                'remaining': payment["remaining"],
                'payment_date': payment["payment_date"],
                'remarks': payment["remarks"],
            })

        conn.close()

        return render_template(
            "payments.html",
            payments=payment_data,
            total_paid=total_paid,
            total_due=total_due,
            current_month=current_month,
            current_year=current_year,
            request=request
        )
    except Exception as e:
        flash(f"Error loading payments: {str(e)}", "danger")
        return redirect("/")

# ==========================================
# RECEIPT
# ==========================================
@app.route("/receipt/<int:id>")
def receipt(id):
    if not session.get("logged_in"):
        return redirect("/login")

    try:
        conn = get_connection()
        payment = conn.execute("""
            SELECT p.*, s.name as student_name, s.father_name, s.class_name, s.section, s.roll_no, s.admission_no
            FROM payments p
            JOIN students s ON p.student_id = s.id
            WHERE p.id = ?
        """, (id,)).fetchone()
        conn.close()

        if not payment:
            flash("Receipt not found.", "danger")
            return redirect("/payments")

        payment_dict = dict(payment)
        payment_dict["months_paid"] = parse_months(payment)
        payment_dict["months_count"] = len(payment_dict["months_paid"])

        return render_template("receipt.html", payment=payment_dict)
    except Exception as e:
        flash(f"Error: {str(e)}", "danger")
        return redirect("/payments")

# ==========================================
# FEE SUBMITTED RECORDS
# ==========================================
@app.route("/fee_submitted", methods=["GET", "POST"])
def fee_submitted():
    if not session.get("logged_in"):
        return redirect("/login")

    conn = get_connection()
    try:
        if request.method == "POST":
            paid_to = request.form["paid_to"]
            receiver_name = request.form.get("receiver_name", "") if paid_to == "Other" else ""
            receiver_details = request.form.get("receiver_details", "") if paid_to == "Other" else ""

            conn.execute("""
                INSERT INTO fee_submitted_records (amount, paying_date, paid_to, receiver_name, receiver_details)
                VALUES (?, ?, ?, ?, ?)
            """, (
                int(request.form["amount"]),
                request.form["paying_date"],
                paid_to,
                receiver_name,
                receiver_details
            ))
            conn.commit()
            flash("✅ Fee submission record added successfully!", "success")
            return redirect("/fee_submitted")

        # Get selected month/year or default to current
        selected_month = request.args.get('month', datetime.now().strftime('%B'))
        selected_year = request.args.get('year', str(datetime.now().year))
        
        # Convert month name to number for LIKE query (e.g., '07' for July)
        month_num = str(list(calendar.month_name).index(selected_month)).zfill(2)
        date_prefix = f"{selected_year}-{month_num}-%"
        
        # Fetch filtered records
        records = conn.execute(
            "SELECT * FROM fee_submitted_records WHERE paying_date LIKE ? ORDER BY id DESC", 
            (date_prefix,)
        ).fetchall()
        
        # Calculate total sum for the filtered records
        total_sum = conn.execute(
            "SELECT SUM(amount) FROM fee_submitted_records WHERE paying_date LIKE ?", 
            (date_prefix,)
        ).fetchone()[0] or 0

        return render_template(
            "fee_submitted.html", 
            records=records, 
            total_sum=total_sum, 
            selected_month=selected_month, 
            selected_year=selected_year, 
            current_year=datetime.now().year
        )
    except Exception as e:
        flash(f"Error: {str(e)}", "danger")
        return redirect("/fee_submitted")
    finally:
        conn.close()

# ==========================================
# TUITION CORNER
# ==========================================
@app.route("/tuition_corner", methods=["GET", "POST"])
def tuition_corner():
    if not session.get("logged_in"):
        return redirect("/login")

    conn = get_connection()
    try:
        if request.method == "POST":
            has_siblings = request.form["has_siblings"]
            sibling_names = request.form.get("sibling_names", "") if has_siblings == 'Yes' else ""
            start_date = int(request.form["start_date"])

            conn.execute("""
                INSERT INTO tuition_students (name, monthly_fee, student_count, has_siblings, sibling_names, joining_date, start_date)
                VALUES (?, ?, ?, ?, ?, ?, ?)
            """, (
                request.form["name"],
                int(request.form["monthly_fee"]),
                int(request.form["student_count"]),
                has_siblings,
                sibling_names,
                str(date.today()),
                start_date
            ))
            conn.commit()
            flash("✅ Tuition student added successfully!", "success")
            return redirect("/tuition_corner")

        selected_months = request.args.getlist('month')
        if not selected_months:
            selected_months = [datetime.now().strftime('%B')]
        selected_year = request.args.get('year', str(datetime.now().year))

        # Calculate cutoff date to filter students
        month_nums = [list(calendar.month_name).index(m) for m in selected_months]
        max_month = max(month_nums)
        last_day = calendar.monthrange(int(selected_year), max_month)[1]
        cutoff_date = f"{selected_year}-{str(max_month).zfill(2)}-{last_day}"

        today = date.today()
        current_month_str = today.strftime('%Y-%m')
        current_day = today.day
        
        raw_students = conn.execute("SELECT * FROM tuition_students WHERE joining_date <= ? ORDER BY id DESC", (cutoff_date,)).fetchall()
        
        selected_yms = []
        for m in selected_months:
            month_num = list(calendar.month_name).index(m)
            selected_yms.append(f"{selected_year}-{str(month_num).zfill(2)}")

        total_monthly_fee = 0
        enhanced_students = []
        
        for s in raw_students:
            s_dict = dict(s)
            s_dict['start_date'] = s_dict['start_date'] if s_dict['start_date'] is not None else 1
            s_dict['balance_due'] = s_dict['balance_due'] if s_dict['balance_due'] is not None else 0
            
            paid_months_list = s_dict['last_paid_month'].split(',') if s_dict['last_paid_month'] else []
            all_selected_paid = all(ym in paid_months_list for ym in selected_yms)
            
            if all_selected_paid and s_dict['balance_due'] == 0:
                s_dict['payment_status'] = 'Paid'
                s_dict['current_dues'] = 0
            elif s_dict['balance_due'] > 0:
                s_dict['payment_status'] = 'Partial'
                s_dict['current_dues'] = s_dict['balance_due']
            else:
                is_past_or_current = any(ym <= current_month_str for ym in selected_yms)
                if is_past_or_current and current_day >= s_dict['start_date']:
                    s_dict['payment_status'] = 'Unpaid'
                    s_dict['current_dues'] = s_dict['monthly_fee'] * len(selected_months)
                else:
                    s_dict['payment_status'] = 'Upcoming'
                    s_dict['current_dues'] = 0
            
            total_monthly_fee += s_dict['monthly_fee'] * len(selected_months)
            enhanced_students.append(s_dict)

        return render_template("tuition_corner.html", students=enhanced_students, total_monthly_fee=total_monthly_fee, selected_months=selected_months, selected_year=selected_year, current_year=today.year)
    except Exception as e:
        return f"<h1>An Error Occurred:</h1><pre style='background:#f1f1f1; padding:20px;'>{str(e)}</pre>", 500
    finally:
        conn.close()

@app.route("/pay_tuition_fee", methods=["POST"])
def pay_tuition_fee():
    if not session.get("logged_in"):
        return redirect("/login")
    
    try:
        student_id = request.form.get("student_id")
        selected_months_str = request.form.get("selected_months_str")
        selected_year = request.form.get("selected_year")
        amount_paid = float(request.form.get("amount_paid", 0))
        
        selected_months = selected_months_str.split(',')
        yms_to_add = []
        for m in selected_months:
            month_num = list(calendar.month_name).index(m)
            yms_to_add.append(f"{selected_year}-{str(month_num).zfill(2)}")
        
        conn = get_connection()
        student = conn.execute("SELECT * FROM tuition_students WHERE id=?", (student_id,)).fetchone()
        
        if student:
            total_payable = (student["monthly_fee"] * len(selected_months)) - (student["balance_due"] or 0)
            new_balance = total_payable - amount_paid

            if new_balance <= 0.01: # Fully paid
                paid_months_list = student["last_paid_month"].split(',') if student["last_paid_month"] else []
                for ym in yms_to_add:
                    if ym not in paid_months_list:
                        paid_months_list.append(ym)
                new_paid_months = ",".join(paid_months_list)
                conn.execute("UPDATE tuition_students SET last_paid_month=?, balance_due=0 WHERE id=?", (new_paid_months, student_id))
                conn.commit()
                flash("✅ Fee fully paid for the selected month(s)!", "success")
            else:
                # Partial payment
                conn.execute("UPDATE tuition_students SET balance_due=? WHERE id=?", (new_balance, student_id))
                conn.commit()
                flash("✅ Partial payment recorded. Remaining balance updated.", "info")
        else:
            flash("❌ Student not found.", "danger")
    except Exception as e:
        flash(f"Error: {str(e)}", "danger")
    finally:
        conn.close()

    query_string = "&".join([f"month={m}" for m in selected_months])
    return redirect(f"/tuition_corner?{query_string}&year={selected_year}")

@app.route("/mark_tuition_paid/<int:id>")
def mark_tuition_paid(id):
    if not session.get("logged_in"):
        return redirect("/login")
    
    try:
        selected_months = request.args.getlist('month')
        if not selected_months:
            selected_months = [datetime.now().strftime('%B')]
        selected_year = request.args.get('year', str(datetime.now().year))
        
        yms_to_add = []
        for m in selected_months:
            month_num = list(calendar.month_name).index(m)
            yms_to_add.append(f"{selected_year}-{str(month_num).zfill(2)}")
        
        conn = get_connection()
        student = conn.execute("SELECT last_paid_month FROM tuition_students WHERE id=?", (id,)).fetchone()
        if student:
            paid_months_list = student["last_paid_month"].split(',') if student["last_paid_month"] else []
            for ym in yms_to_add:
                if ym not in paid_months_list:
                    paid_months_list.append(ym)
            new_paid_months = ",".join(paid_months_list)
            conn.execute("UPDATE tuition_students SET last_paid_month=?, balance_due=0 WHERE id=?", (new_paid_months, id))
            conn.commit()
            flash("✅ Marked as fully paid for the selected month(s)!", "success")
        else:
            flash("❌ Student not found.", "danger")
    except Exception as e:
        flash(f"Error: {str(e)}", "danger")
    finally:
        conn.close()

    query_string = "&".join([f"month={m}" for m in selected_months])
    return redirect(f"/tuition_corner?{query_string}&year={selected_year}")

@app.route("/delete_tuition/<int:id>")
def delete_tuition(id):
    if not session.get("logged_in"):
        return redirect("/login")
    
    try:
        conn = get_connection()
        conn.execute("DELETE FROM tuition_students WHERE id=?", (id,))
        conn.commit()
        flash("🗑️ Tuition student deleted successfully!", "warning")
    except Exception as e:
        flash(f"Error: {str(e)}", "danger")
    finally:
        conn.close()

    return redirect("/tuition_corner")

# ==========================================
# LOGIN
# ==========================================
@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        username = request.form["username"]
        password = request.form["password"]

        conn = get_connection()
        user = conn.execute("SELECT * FROM users WHERE username=?", (username,)).fetchone()
        conn.close()

        if user and check_password_hash(user["password_hash"], password):
            session.clear()
            session["logged_in"] = True
            session["user_id"] = user["id"]
            session["username"] = user["username"]
            flash("Welcome back, Administrator!", "success")
            return redirect("/")
        else:
            flash("Invalid Username or Password. Please try again.", "danger")
            return redirect("/login")

    return render_template("login.html")

# ==========================================
# LOGOUT
# ==========================================
@app.route("/logout")
def logout():
    session.clear()
    flash("You have been logged out successfully.", "info")
    return redirect("/login")

# ==========================================
# ATTENDANCE
# ==========================================
@app.route("/attendance", methods=["GET", "POST"])
def attendance():
    if not session.get("logged_in"):
        return redirect("/login")

    try:
        conn = get_connection()
        classes = conn.execute("SELECT DISTINCT class_name FROM students WHERE status='Active' ORDER BY class_name").fetchall()

        selected_class = request.args.get("class_name")
        students = []

        if selected_class:
            students = conn.execute("SELECT * FROM students WHERE class_name=? AND status='Active' ORDER BY name", (selected_class,)).fetchall()

        if request.method == "POST":
            today_str = str(date.today())
            for key, value in request.form.items():
                if key.startswith("status_"):
                    student_id = int(key.split("_")[1])
                    conn.execute("""
                        INSERT OR REPLACE INTO attendance (student_id, attendance_date, status)
                        VALUES (?, ?, ?)
                    """, (student_id, today_str, value))

            conn.commit()
            conn.close()
            flash(f"✅ Attendance for Class {request.form.get('class_name')} saved successfully!", "success")
            return redirect("/")

        conn.close()
        return render_template("attendance.html", classes=classes, students=students, selected_class=selected_class, today=date.today())
    except Exception as e:
        flash(f"Error: {str(e)}", "danger")
        return redirect("/")

# ==========================================
# TEACHERS
# ==========================================
@app.route("/teachers", methods=["GET", "POST"])
def teachers():
    if not session.get("logged_in"):
        return redirect("/login")

    try:
        conn = get_connection()

        if request.method == "POST":
            conn.execute("""
                INSERT INTO teachers (teacher_id, name, phone, email, designation, monthly_salary, joining_date)
                VALUES (?, ?, ?, ?, ?, ?, ?)
            """, (
                request.form["teacher_id"],
                request.form["name"],
                request.form["phone"],
                request.form["email"],
                request.form["designation"],
                int(request.form["monthly_salary"]),
                str(date.today())
            ))
            conn.commit()
            conn.close()
            flash("✅ Teacher registered successfully!", "success")
            return redirect("/teachers")

        teachers_list = conn.execute("SELECT * FROM teachers ORDER BY id DESC").fetchall()
        conn.close()
        return render_template("teachers.html", teachers=teachers_list)
    except Exception as e:
        flash(f"Error: {str(e)}", "danger")
        return redirect("/")

# ==========================================
# PAY SALARY
# ==========================================
@app.route("/pay_salary", methods=["GET", "POST"])
def pay_salary():
    if not session.get("logged_in"):
        return redirect("/login")

    try:
        conn = get_connection()
        teachers_list = conn.execute("SELECT * FROM teachers WHERE status='Active' ORDER BY name").fetchall()

        if request.method == "POST":
            conn.execute("""
                INSERT INTO salaries (teacher_id, payment_date, month, year, amount_paid, remarks)
                VALUES (?, ?, ?, ?, ?, ?)
            """, (
                int(request.form["teacher_id"]),
                str(date.today()),
                request.form["month"],
                int(request.form["year"]),
                int(request.form["amount_paid"]),
                request.form["remarks"]
            ))
            conn.commit()
            conn.close()
            flash("✅ Salary payment recorded successfully!", "success")
            return redirect("/salary_history")

        conn.close()
        return render_template("pay_salary.html", teachers=teachers_list)
    except Exception as e:
        flash(f"Error: {str(e)}", "danger")
        return redirect("/")

# ==========================================
# SALARY HISTORY
# ==========================================
@app.route("/salary_history")
def salary_history():
    if not session.get("logged_in"):
        return redirect("/login")

    try:
        conn = get_connection()
        
        search_query = request.args.get('search', '')
        month_filter = request.args.get('month', '')
        year_filter = request.args.get('year', '')
        amount_range = request.args.get('amount_range', '')

        base_query = """
            SELECT sal.*, t.name as teacher_name, t.designation
            FROM salaries sal
            JOIN teachers t ON sal.teacher_id = t.id
            WHERE 1=1
        """
        params = []

        if search_query:
            base_query += " AND (t.name LIKE ? OR t.designation LIKE ?)"
            params.extend([f'%{search_query}%', f'%{search_query}%'])
        
        if month_filter:
            base_query += " AND sal.month = ?"
            params.append(month_filter)
            
        if year_filter:
            base_query += " AND sal.year = ?"
            params.append(int(year_filter))

        if amount_range:
            if amount_range == '0-10000':
                base_query += " AND sal.amount_paid >= 0 AND sal.amount_paid <= 10000"
            elif amount_range == '10000-20000':
                base_query += " AND sal.amount_paid > 10000 AND sal.amount_paid <= 20000"
            elif amount_range == '20000-30000':
                base_query += " AND sal.amount_paid > 20000 AND sal.amount_paid <= 30000"
            elif amount_range == '30000+':
                base_query += " AND sal.amount_paid > 30000"

        base_query += " ORDER BY sal.id DESC"

        history = conn.execute(base_query, params).fetchall()

        total_disbursed = conn.execute("SELECT SUM(amount_paid) FROM salaries").fetchone()[0] or 0
        total_payments = conn.execute("SELECT COUNT(*) FROM salaries").fetchone()[0] or 0
        avg_salary = 0 if total_payments == 0 else total_disbursed / total_payments
        staff_count = conn.execute("SELECT COUNT(*) FROM teachers WHERE status='Active'").fetchone()[0] or 0
        current_month = datetime.now().strftime('%B')
        current_year = datetime.now().year

        conn.close()

        return render_template(
            "salary_history.html",
            history=history,
            total_disbursed=total_disbursed,
            total_payments=total_payments,
            avg_salary=avg_salary,
            staff_count=staff_count,
            current_month=current_month,
            current_year=current_year,
            request=request
        )
    except Exception as e:
        flash(f"Error: {str(e)}", "danger")
        return redirect("/")

# ==========================================
# SETTINGS
# ==========================================
@app.route("/settings")
def settings():
    if not session.get("logged_in"):
        return redirect("/login")
    return render_template("settings.html")

# ==========================================
# CHANGE USERNAME
# ==========================================
@app.route("/change_username", methods=["POST"])
def change_username():
    if not session.get("logged_in"):
        return redirect("/login")

    user_id = session.get("user_id")
    new_username = request.form.get("new_username", "").strip()
    confirm_username = request.form.get("confirm_username", "").strip()

    if not user_id:
        flash("❌ Session expired. Please login again.", "danger")
        return redirect("/login")

    if new_username != confirm_username:
        flash("❌ Usernames do not match!", "danger")
    elif len(new_username) < 3:
        flash("❌ Username must be at least 3 characters!", "danger")
    else:
        conn = get_connection()
        try:
            existing_user = conn.execute("SELECT id FROM users WHERE username=? AND id != ?", (new_username, user_id)).fetchone()
            if existing_user:
                flash("❌ Username already exists!", "danger")
            else:
                conn.execute("UPDATE users SET username=? WHERE id=?", (new_username, user_id))
                conn.commit()
                session["username"] = new_username
                flash(f"✅ Username updated successfully to '{new_username}'!", "success")
        except Exception as e:
            flash(f"❌ Error updating username: {str(e)}", "danger")
        finally:
            conn.close()

    return redirect("/settings")

# ==========================================
# CHANGE PASSWORD
# ==========================================
@app.route("/change_password", methods=["POST"])
def change_password():
    if not session.get("logged_in"):
        return redirect("/login")

    user_id = session.get("user_id")
    current_password = request.form.get("current_password", "")
    new_password = request.form.get("new_password", "")
    confirm_password = request.form.get("confirm_password", "")

    if not user_id:
        flash("❌ Session expired. Please login again.", "danger")
        return redirect("/login")

    conn = get_connection()
    user = conn.execute("SELECT * FROM users WHERE id=?", (user_id,)).fetchone()

    if not user:
        flash("❌ User not found. Please login again.", "danger")
        session.clear()
        conn.close()
        return redirect("/login")
    elif not check_password_hash(user["password_hash"], current_password):
        flash("❌ Current password is incorrect!", "danger")
    elif new_password != confirm_password:
        flash("❌ Passwords do not match!", "danger")
    elif len(new_password) < 8:
        flash("❌ Password must be at least 8 characters!", "danger")
    else:
        new_hash = generate_password_hash(new_password)
        conn.execute("UPDATE users SET password_hash=? WHERE id=?", (new_hash, user_id))
        conn.commit()
        flash("✅ Password changed successfully! Please login again.", "success")
        session.clear()
        conn.close()
        return redirect("/login")

    conn.close()
    return redirect("/settings")

# ==========================================
# BACKUP DATABASE
# ==========================================
@app.route("/backup_database")
def backup_database():
    if not session.get("logged_in"):
        return redirect("/login")

    try:
        source_file = os.path.join(DATABASE_FOLDER, "school.db")
        backup_file = os.path.join(DATABASE_FOLDER, "school_backup.db")

        if os.path.exists(source_file):
            shutil.copy2(source_file, backup_file)
            flash("✅ Database backup created successfully!", "success")
        else:
            flash("❌ Database file not found.", "danger")
    except Exception as e:
        flash(f"❌ Backup failed: {str(e)}", "danger")

    return redirect("/settings")

# ==========================================
# CLEAR PAYMENTS
# ==========================================
@app.route("/clear_payments")
def clear_payments():
    if not session.get("logged_in"):
        return redirect("/login")

    try:
        conn = get_connection()
        conn.execute("DELETE FROM payments")
        conn.commit()
        conn.close()
        flash("⚠️ All financial transaction logs have been reset successfully.", "warning")
    except Exception as e:
        flash(f"❌ Error: {str(e)}", "danger")

    return redirect("/settings")

# ==========================================
# EXPORT STUDENTS TO EXCEL
# ==========================================
@app.route("/export_students")
def export_students():
    if not session.get("logged_in"):
        return redirect("/login")

    try:
        conn = get_connection()
        
        students = conn.execute("SELECT * FROM students ORDER BY class_name, name").fetchall()
        
        output = BytesIO()
        workbook = xlsxwriter.Workbook(output, {'in_memory': True})
        worksheet = workbook.add_worksheet('Students Report')
        
        header_format = workbook.add_format({
            'bold': True, 'bg_color': '#2d3748', 'font_color': 'white',
            'border': 1, 'align': 'center', 'valign': 'vcenter', 'font_size': 12,
        })
        cell_format = workbook.add_format({
            'border': 1, 'align': 'left', 'valign': 'vcenter', 'font_size': 11,
        })
        center_format = workbook.add_format({
            'border': 1, 'align': 'center', 'valign': 'vcenter', 'font_size': 11,
        })
        money_format = workbook.add_format({
            'border': 1, 'align': 'right', 'valign': 'vcenter', 'font_size': 11, 'num_format': '#,##0',
        })
        
        worksheet.set_column('A:A', 6)
        worksheet.set_column('B:B', 15)
        worksheet.set_column('C:C', 25)
        worksheet.set_column('D:D', 20)
        worksheet.set_column('E:E', 12)
        worksheet.set_column('F:F', 10)
        worksheet.set_column('G:G', 10)
        worksheet.set_column('H:H', 15)
        worksheet.set_column('I:I', 30)
        worksheet.set_column('J:J', 14)
        worksheet.set_column('K:K', 14)
        worksheet.set_column('L:L', 12)
        
        headers = ['ID', 'Admission No', 'Name', 'Father Name', 'Class', 'Section', 'Roll No', 'Phone', 'Address', 'Monthly Fee', 'Total Dues', 'Status']
        for col, header in enumerate(headers):
            worksheet.write(4, col, header, header_format)
        
        row = 5
        for s in students:
            payments = conn.execute("SELECT * FROM payments WHERE student_id = ? ORDER BY id DESC", (s["id"],)).fetchall()
            total_dues = payments[0]["remaining"] if payments else 0
            
            worksheet.write_number(row, 0, s["id"], center_format)
            worksheet.write_string(row, 1, s["admission_no"] or '', cell_format)
            worksheet.write_string(row, 2, s["name"] or '', cell_format)
            worksheet.write_string(row, 3, s["father_name"] or '', cell_format)
            worksheet.write_string(row, 4, s["class_name"] or '', cell_format)
            worksheet.write_string(row, 5, s["section"] or '', center_format)
            worksheet.write_string(row, 6, s["roll_no"] or '', center_format)
            worksheet.write_string(row, 7, s["phone"] or '', cell_format)
            worksheet.write_string(row, 8, s["address"] or '', cell_format)
            worksheet.write_number(row, 9, s["monthly_fee"] or 0, money_format)
            worksheet.write_number(row, 10, total_dues, money_format)
            worksheet.write_string(row, 11, s["status"] or 'Active', center_format)
            row += 1
        
        worksheet.freeze_panes(5, 0)
        worksheet.autofilter(4, 0, row - 1, 11)
        
        conn.close()
        workbook.close()
        output.seek(0)
        filename = f"Students_Report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        
        return send_file(
            output,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name=filename
        )
    except Exception as e:
        flash(f"Error exporting to Excel: {str(e)}", "danger")
        return redirect("/")

# ==========================================
# RUN APP
# ==========================================
if __name__ == "__main__":
    app.run(debug=True)