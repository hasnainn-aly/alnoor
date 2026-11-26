import sqlite3
import os
import shutil
import json
from datetime import datetime

DATABASE_FOLDER = "database"
DATABASE_FILE = os.path.join(DATABASE_FOLDER, "school.db")


def get_connection():
    if not os.path.exists(DATABASE_FOLDER):
        os.makedirs(DATABASE_FOLDER)

    conn = sqlite3.connect(DATABASE_FILE)
    conn.row_factory = sqlite3.Row
    return conn


def create_tables():

    conn = get_connection()
    cursor = conn.cursor()

    # ==========================================
    # STUDENTS TABLE
    # ==========================================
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

    # ==========================================
    # PAYMENTS TABLE - Multi-month support
    # ==========================================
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
            FOREIGN KEY(student_id) REFERENCES students(id)
        )
    """)

    # Check if new columns exist, if not add them (for existing databases)
    try:
        cursor.execute("SELECT registration_fee FROM payments LIMIT 1")
    except sqlite3.OperationalError:
        # Column doesn't exist, add it
        columns_to_add = [
            ("registration_fee", "REAL DEFAULT 0"),
            ("late_fee", "REAL DEFAULT 0"),
            ("other_charges", "REAL DEFAULT 0"),
            ("discount", "REAL DEFAULT 0"),
            ("discount_reason", "TEXT"),
            ("payment_notes", "TEXT"),
            ("months_paid", "TEXT"),     # ADDED: For multi-month JSON array
            ("base_amount", "REAL DEFAULT 0") # ADDED: For tuition fee before extras
        ]
        for col_name, col_type in columns_to_add:
            try:
                cursor.execute(f"ALTER TABLE payments ADD COLUMN {col_name} {col_type}")
                print(f"✅ Added column: {col_name}")
            except sqlite3.OperationalError as e:
                if "duplicate column name" not in str(e).lower():
                    print(f"⚠️ Could not add column {col_name}: {e}")

        print("✅ Added new columns to payments table for multi-month support!")

    # ==========================================
    # ATTENDANCE TABLE
    # ==========================================
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS attendance(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        student_id INTEGER,
        attendance_date TEXT,
        status TEXT, -- 'Present' or 'Absent'
        FOREIGN KEY(student_id) REFERENCES students(id),
        UNIQUE(student_id, attendance_date) -- Prevents duplicate entries for the same day
    )
    """)

    # ==========================================
    # TEACHERS TABLE
    # ==========================================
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

    # ==========================================
    # SALARIES TABLE
    # ==========================================
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS salaries(
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        teacher_id INTEGER,
        payment_date TEXT,
        month TEXT,
        year INTEGER,
        amount_paid INTEGER,
        remarks TEXT,
        FOREIGN KEY(teacher_id) REFERENCES teachers(id)
    )
    """)

    # ==========================================
    # CREATE INDEXES FOR BETTER PERFORMANCE
    # ==========================================

    # Students table indexes
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_students_name ON students(name)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_students_class ON students(class_name)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_students_admission ON students(admission_no)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_students_status ON students(status)")

    # Payments table indexes
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_payments_student ON payments(student_id)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_payments_date ON payments(payment_date)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_payments_month_year ON payments(month, year)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_payments_receipt ON payments(receipt_no)")

    # Attendance table indexes
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_attendance_student ON attendance(student_id)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_attendance_date ON attendance(attendance_date)")

    # Teachers table indexes
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_teachers_name ON teachers(name)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_teachers_status ON teachers(status)")

    # Salaries table indexes
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_salaries_teacher ON salaries(teacher_id)")
    cursor.execute("CREATE INDEX IF NOT EXISTS idx_salaries_month_year ON salaries(month, year)")

    conn.commit()
    conn.close()

    print("✅ Database tables created/updated successfully!")
    print("✅ Indexes created for better performance!")


# ==========================================
# FEE COLLECTION FUNCTIONS (NEW)
# ==========================================

def insert_fee_receipt(student_id, receipt_no, months_json, base_amount, total_amount, paid_amount, reg_fee, late_fee, other_charges, discount, discount_reason, notes, year):
    """Insert a new multi-month fee receipt into the database"""
    conn = get_connection()
    cursor = conn.cursor()
    
    # Ensure months_json is stored as a string
    if isinstance(months_json, list):
        months_json = json.dumps(months_json)
        
    # For backward compatibility with older views, set 'month' to the first month or 'Multiple'
    try:
        months_list = json.loads(months_json)
        first_month = months_list[0] if months_list else "N/A"
        months_count = len(months_list)
    except:
        first_month = "N/A"
        months_count = 0

    sql = """
        INSERT INTO payments (
            student_id, receipt_no, months_paid, month, payment_date, year,
            fee_amount, base_amount, paid_amount, remaining,
            registration_fee, late_fee, other_charges, discount, discount_reason, payment_notes
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """
    
    try:
        cursor.execute(sql, (
            student_id, receipt_no, months_json, first_month, datetime.now().strftime('%Y-%m-%d'), year,
            total_amount, base_amount, paid_amount, 0, # Remaining is 0 because they paid in full
            reg_fee, late_fee, other_charges, discount, discount_reason, notes
        ))
        conn.commit()
        return True
    except Exception as e:
        print(f"❌ Error inserting fee receipt: {e}")
        return False
    finally:
        conn.close()


def get_payment_by_receipt(receipt_no):
    """Get a single payment by its receipt number (Used for receipt.html)"""
    conn = get_connection()
    payment = conn.execute("""
        SELECT p.*, s.name as student_name, s.class_name, s.section, s.admission_no, s.father_name
        FROM payments p
        JOIN students s ON p.student_id = s.id
        WHERE p.receipt_no = ?
    """, (receipt_no,)).fetchone()
    conn.close()
    return payment


# ==========================================
# HELPER FUNCTIONS FOR DATABASE OPERATIONS
# ==========================================

def get_student_by_id(student_id):
    """Get a student by ID"""
    conn = get_connection()
    student = conn.execute(
        "SELECT * FROM students WHERE id = ?",
        (student_id,)
    ).fetchone()
    conn.close()
    return student


def get_students_by_class(class_name):
    """Get all students in a class"""
    conn = get_connection()
    students = conn.execute(
        "SELECT * FROM students WHERE class_name = ? AND status = 'Active' ORDER BY name",
        (class_name,)
    ).fetchall()
    conn.close()
    return students


def get_payments_by_student(student_id):
    """Get all payments for a student"""
    conn = get_connection()
    payments = conn.execute(
        """SELECT p.*, s.name as student_name, s.class_name, s.section, s.admission_no
           FROM payments p
           JOIN students s ON p.student_id = s.id
           WHERE p.student_id = ?
           ORDER BY p.payment_date DESC""",
        (student_id,)
    ).fetchall()
    conn.close()
    return payments


def get_total_collection():
    """Get total collection amount"""
    conn = get_connection()
    total = conn.execute(
        "SELECT SUM(paid_amount) FROM payments"
    ).fetchone()[0] or 0
    conn.close()
    return total


def get_pending_fees():
    """Get total pending fees"""
    conn = get_connection()
    pending = conn.execute(
        "SELECT SUM(remaining) FROM payments"
    ).fetchone()[0] or 0
    conn.close()
    return pending


def get_teacher_by_id(teacher_id):
    """Get a teacher by ID"""
    conn = get_connection()
    teacher = conn.execute(
        "SELECT * FROM teachers WHERE id = ?",
        (teacher_id,)
    ).fetchone()
    conn.close()
    return teacher


def get_salary_history_by_teacher(teacher_id):
    """Get salary history for a teacher"""
    conn = get_connection()
    history = conn.execute(
        """SELECT s.*, t.name as teacher_name, t.designation
           FROM salaries s
           JOIN teachers t ON s.teacher_id = t.id
           WHERE s.teacher_id = ?
           ORDER BY s.payment_date DESC""",
        (teacher_id,)
    ).fetchall()
    conn.close()
    return history


def get_attendance_by_date(attendance_date):
    """Get attendance for a specific date"""
    conn = get_connection()
    attendance = conn.execute(
        """SELECT a.*, s.name as student_name, s.class_name
           FROM attendance a
           JOIN students s ON a.student_id = s.id
           WHERE a.attendance_date = ?""",
        (attendance_date,)
    ).fetchall()
    conn.close()
    return attendance


def get_attendance_by_student(student_id):
    """Get attendance history for a student"""
    conn = get_connection()
    attendance = conn.execute(
        "SELECT * FROM attendance WHERE student_id = ? ORDER BY attendance_date DESC",
        (student_id,)
    ).fetchall()
    conn.close()
    return attendance


def get_student_count():
    """Get total number of students"""
    conn = get_connection()
    count = conn.execute(
        "SELECT COUNT(*) FROM students WHERE status = 'Active'"
    ).fetchone()[0] or 0
    conn.close()
    return count


def get_teacher_count():
    """Get total number of teachers"""
    conn = get_connection()
    count = conn.execute(
        "SELECT COUNT(*) FROM teachers WHERE status = 'Active'"
    ).fetchone()[0] or 0
    conn.close()
    return count


def get_payment_count():
    """Get total number of payments"""
    conn = get_connection()
    count = conn.execute(
        "SELECT COUNT(*) FROM payments"
    ).fetchone()[0] or 0
    conn.close()
    return count


def get_salary_count():
    """Get total number of salary payments"""
    conn = get_connection()
    count = conn.execute(
        "SELECT COUNT(*) FROM salaries"
    ).fetchone()[0] or 0
    conn.close()
    return count


# ==========================================
# DATABASE MAINTENANCE FUNCTIONS
# ==========================================

def vacuum_database():
    """Optimize database by removing unused space"""
    conn = get_connection()
    conn.execute("VACUUM")
    conn.close()
    print("✅ Database vacuumed successfully!")


def get_database_size():
    """Get database file size in MB"""
    if os.path.exists(DATABASE_FILE):
        size_bytes = os.path.getsize(DATABASE_FILE)
        size_mb = size_bytes / (1024 * 1024)
        return f"{size_mb:.2f} MB"
    return "0 MB"


def backup_database(backup_name=None):
    """Create a backup of the database"""
    if not backup_name:
        backup_name = f"school_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.db"

    backup_path = os.path.join(DATABASE_FOLDER, backup_name)

    try:
        if os.path.exists(DATABASE_FILE):
            shutil.copy2(DATABASE_FILE, backup_path)
            return True, f"Backup created: {backup_name}"
        return False, "Database file not found"
    except Exception as e:
        return False, str(e)


if __name__ == "__main__":
    create_tables()
    print(f"✅ Database created successfully at: {DATABASE_FILE}")
    print(f"📊 Database size: {get_database_size()}")