from flask import Flask, render_template, request, jsonify, send_from_directory, redirect, url_for, session
import sqlite3
import os
import traceback
import glob
from datetime import datetime
from werkzeug.utils import secure_filename
import pandas as pd

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, 'members.db')


def resolve_template_dir():
    """Use the normal templates folder, or fall back to the latest cleaned backup."""
    default_templates = os.path.join(BASE_DIR, 'templates')
    if os.path.isdir(default_templates):
        return default_templates

    backup_templates = sorted(
        glob.glob(os.path.join(BASE_DIR, 'templates_backup_*', 'templates')),
        reverse=True
    )
    if backup_templates:
        return backup_templates[0]

    return default_templates


TEMPLATE_DIR = resolve_template_dir()

app = Flask(__name__, template_folder=TEMPLATE_DIR)
app.config['TEMPLATES_AUTO_RELOAD'] = True
app.secret_key = "supersecretkey"

# ==================== CONFIGURATION ====================

app.config['UPLOAD_FOLDER'] = os.path.join(BASE_DIR, 'static', 'uploads')
app.config['DOCUMENT_FOLDER'] = os.path.join(BASE_DIR, 'static', 'documents')
app.config['PHOTO_GALLERY_FOLDER'] = os.path.join(BASE_DIR, 'static', 'gallery')
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024
app.config['ALLOWED_EXTENSIONS'] = {'png', 'jpg', 'jpeg', 'gif'}
app.config['ALLOWED_DOCUMENT_EXTENSIONS'] = {'pdf', 'doc', 'docx', 'xls', 'xlsx', 'txt'}
app.config['ALLOWED_GALLERY_EXTENSIONS'] = {'png', 'jpg', 'jpeg', 'gif', 'webp'}

ADMIN_USER = "Reyaz Wani"
ADMIN_PASS = "Reyaz@5748"

# Create folders
for folder in [app.config['UPLOAD_FOLDER'], app.config['DOCUMENT_FOLDER'], 
               app.config['PHOTO_GALLERY_FOLDER'], os.path.join(BASE_DIR, 'static', 'photos'),
               os.path.join(BASE_DIR, 'static', 'logo')]:
    os.makedirs(folder, exist_ok=True)

PHOTO_FOLDER = os.path.join(BASE_DIR, 'static', 'photos')

# ==================== DATABASE FUNCTIONS ====================
def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    """Create all tables"""
    with get_db() as conn:
        conn.executescript('''
            CREATE TABLE IF NOT EXISTS members (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                CODE_NO TEXT UNIQUE,
                MEMBER_NO TEXT,
                FPP_NO TEXT,
                NAME TEXT,
                ADDRESS TEXT,
                MOBILE TEXT,
                CELL_NO TEXT
            );
            
            CREATE TABLE IF NOT EXISTS family_protection (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                CODE_NO TEXT UNIQUE,
                MEMBER_NO TEXT,
                FPP_NO TEXT,
                NAME TEXT,
                CELL_NO TEXT,
                ADDRESS TEXT,
                DOR TEXT,
                NOMINATION TEXT,
                ZONE TEXT
            );
            
            CREATE TABLE IF NOT EXISTS applications (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                APPLICATION_ID TEXT UNIQUE,
                SUBMISSION_DATE TEXT,
                NAME TEXT,
                CODE_NO TEXT,
                ADDRESS TEXT,
                NOMINEE_NAME TEXT,
                RETIREMENT_DATE TEXT,
                ACCOUNT_NO TEXT,
                PHOTO_FILENAME TEXT,
                STATUS TEXT
            );
            
            CREATE TABLE IF NOT EXISTS urgent_messages (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                title TEXT NOT NULL,
                content TEXT NOT NULL,
                date_added TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            );
        ''')
        conn.commit()
    print("Database tables created")

def ensure_db_schema():
    """Keep existing databases aligned with the current schema."""
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("PRAGMA table_info(family_protection)")
        columns = {row["name"] for row in cur.fetchall()}
        if "MEMBER_NO" not in columns:
            conn.execute("ALTER TABLE family_protection ADD COLUMN MEMBER_NO TEXT")
        conn.commit()

def get_family_excel_files():
    """Use DATA.xlsx only as the family protection source."""
    data_file = os.path.join(BASE_DIR, 'DATA.xlsx')
    return [data_file] if os.path.exists(data_file) else []

def sync_family_records_from_members():
    """Backfill missing family-protection fields from the members table."""
    with get_db() as conn:
        conn.execute("""
            UPDATE family_protection
            SET
                MEMBER_NO = CASE
                    WHEN MEMBER_NO IS NULL OR MEMBER_NO = '' OR MEMBER_NO = 'NOT AVAILABLE'
                        THEN COALESCE((SELECT MEMBER_NO FROM members WHERE members.CODE_NO = family_protection.CODE_NO), MEMBER_NO)
                    ELSE MEMBER_NO
                END,
                FPP_NO = CASE
                    WHEN FPP_NO IS NULL OR FPP_NO = '' OR FPP_NO = '000000'
                        THEN COALESCE((SELECT FPP_NO FROM members WHERE members.CODE_NO = family_protection.CODE_NO), FPP_NO)
                    ELSE FPP_NO
                END,
                ADDRESS = CASE
                    WHEN ADDRESS IS NULL OR TRIM(ADDRESS) = ''
                        THEN COALESCE((SELECT ADDRESS FROM members WHERE members.CODE_NO = family_protection.CODE_NO), ADDRESS)
                    ELSE ADDRESS
                END,
                CELL_NO = CASE
                    WHEN CELL_NO IS NULL OR CELL_NO = '' OR CELL_NO = 'NOT AVAILABLE' OR CELL_NO = '0'
                        THEN COALESCE(
                            (
                                SELECT CASE
                                    WHEN members.CELL_NO IS NOT NULL AND members.CELL_NO NOT IN ('', '0', 'NOT AVAILABLE')
                                        THEN members.CELL_NO
                                    WHEN members.MOBILE IS NOT NULL AND members.MOBILE NOT IN ('', '0', 'NOT AVAILABLE')
                                        THEN members.MOBILE
                                    ELSE NULL
                                END
                                FROM members
                                WHERE members.CODE_NO = family_protection.CODE_NO
                            ),
                            CELL_NO
                        )
                    ELSE CELL_NO
                END
            WHERE CODE_NO IN (SELECT CODE_NO FROM members)
        """)
        conn.commit()

def sync_member_records_from_family():
    """Backfill missing member fields from the family-protection table."""
    with get_db() as conn:
        conn.execute("""
            UPDATE members
            SET
                FPP_NO = CASE
                    WHEN FPP_NO IS NULL OR FPP_NO = '' OR FPP_NO = '000000'
                        THEN COALESCE((SELECT FPP_NO FROM family_protection WHERE family_protection.CODE_NO = members.CODE_NO), FPP_NO)
                    ELSE FPP_NO
                END,
                ADDRESS = CASE
                    WHEN ADDRESS IS NULL OR TRIM(ADDRESS) = ''
                        THEN COALESCE((SELECT ADDRESS FROM family_protection WHERE family_protection.CODE_NO = members.CODE_NO), ADDRESS)
                    ELSE ADDRESS
                END,
                CELL_NO = CASE
                    WHEN CELL_NO IS NULL OR CELL_NO = '' OR CELL_NO = 'NOT AVAILABLE' OR CELL_NO = '0'
                        THEN COALESCE(
                            (
                                SELECT CELL_NO
                                FROM family_protection
                                WHERE family_protection.CODE_NO = members.CODE_NO
                                  AND CELL_NO IS NOT NULL
                                  AND CELL_NO NOT IN ('', 'NOT AVAILABLE', '0')
                            ),
                            CELL_NO
                        )
                    ELSE CELL_NO
                END,
                MOBILE = CASE
                    WHEN MOBILE IS NULL OR MOBILE = '' OR MOBILE = 'NOT AVAILABLE' OR MOBILE = '0'
                        THEN COALESCE(
                            (
                                SELECT CELL_NO
                                FROM family_protection
                                WHERE family_protection.CODE_NO = members.CODE_NO
                                  AND CELL_NO IS NOT NULL
                                  AND CELL_NO NOT IN ('', 'NOT AVAILABLE', '0')
                            ),
                            MOBILE
                        )
                    ELSE MOBILE
                END
            WHERE CODE_NO IN (SELECT CODE_NO FROM family_protection)
        """)
        conn.commit()

def import_from_excel():
    """Import data from Excel files to SQLite"""
    members_file = os.path.join(BASE_DIR, 'members.xlsx')
    family_files = get_family_excel_files()
    fpp_file = family_files[0] if family_files else None
    dor_normalizer = globals().get(
        'normalize_dor_mm_yy',
        lambda value: str(value).strip() if value else ''
    )
    
    # Import members
    if os.path.exists(members_file):
        try:
            df = pd.read_excel(members_file, dtype=str)
            df = df.fillna('')
            print(f"Members columns: {list(df.columns)}")
            
            with get_db() as conn:
                count = 0
                for _, row in df.iterrows():
                    code = str(row.get('CODE_NO', '')).strip()
                    if not code or code == 'nan':
                        continue
                    
                    code = ''.join(code.split()).zfill(6)
                    
                    # Get MEMBER_NO
                    member_no = ''
                    if 'MEMBER NO' in df.columns:
                        member_no = str(row.get('MEMBER NO', '')).strip()
                    elif 'MEMBER_NO' in df.columns:
                        member_no = str(row.get('MEMBER_NO', '')).strip()
                    
                    member_no = ''.join(filter(str.isdigit, member_no))
                    if not member_no or member_no == '0':
                        member_no = 'NOT AVAILABLE'
                    else:
                        member_no = member_no.zfill(6)
                    
                    # Get FPP_NO
                    fpp_no = ''
                    if 'FPP NO' in df.columns:
                        fpp_no = str(row.get('FPP NO', '')).strip()
                    elif 'FPP_NO' in df.columns:
                        fpp_no = str(row.get('FPP_NO', '')).strip()
                    
                    fpp_no = ''.join(filter(str.isdigit, fpp_no))
                    if not fpp_no or fpp_no == '0':
                        fpp_no = '000000'
                    else:
                        fpp_no = fpp_no.zfill(6)
                    
                    name = str(row.get('NAME', '')).upper()
                    address = str(row.get('ADDRESS', '')).upper()
                    
                    # Handle mobile
                    mobile = ''
                    if 'MOBILE NO' in df.columns:
                        mobile = str(row.get('MOBILE NO', '')).strip()
                    elif 'MOBILE' in df.columns:
                        mobile = str(row.get('MOBILE', '')).strip()
                    
                    if '.' in mobile:
                        mobile = mobile.split('.')[0]
                    mobile = ''.join(filter(str.isdigit, mobile))
                    if not mobile or mobile == '0':
                        mobile = 'NOT AVAILABLE'
                    
                    # Handle cell_no
                    cell_no = ''
                    if 'CELL NO' in df.columns:
                        cell_no = str(row.get('CELL NO', '')).strip()
                    elif 'CELL_NO' in df.columns:
                        cell_no = str(row.get('CELL_NO', '')).strip()
                    elif 'CELL_NO\xa0' in df.columns:
                        cell_no = str(row.get('CELL_NO\xa0', '')).strip()
                    
                    cell_no = ''.join(filter(str.isdigit, cell_no))
                    if not cell_no or cell_no == '0':
                        cell_no = 'NOT AVAILABLE'
                    
                    conn.execute('''
                        INSERT OR REPLACE INTO members 
                        (CODE_NO, MEMBER_NO, FPP_NO, NAME, ADDRESS, MOBILE, CELL_NO)
                        VALUES (?, ?, ?, ?, ?, ?, ?)
                    ''', (code, member_no, fpp_no, name, address, mobile, cell_no))
                    count += 1
                conn.commit()
                print(f"Imported {count} members")
        except Exception as e:
            print(f"Error importing members: {e}")
            traceback.print_exc()
    
    # Import family protection
    if fpp_file and os.path.exists(fpp_file):
        try:
            df = pd.read_excel(fpp_file, dtype=str)
            df = df.fillna('')
            print(f"Family Protection columns from {os.path.basename(fpp_file)}: {list(df.columns)}")
            
            with get_db() as conn:
                count = 0
                for _, row in df.iterrows():
                    code = str(row.get('CODE_NO', '')).strip()
                    if not code or code == 'nan':
                        continue
                    
                    code = code.zfill(6)
                    
                    member_no = ''
                    if 'MEMBER NO' in df.columns:
                        member_no = str(row.get('MEMBER NO', '')).strip()
                    elif 'MEMBER_NO' in df.columns:
                        member_no = str(row.get('MEMBER_NO', '')).strip()

                    member_no = ''.join(filter(str.isdigit, member_no))
                    if not member_no or member_no == '0':
                        member_no = 'NOT AVAILABLE'
                    else:
                        member_no = member_no.zfill(6)

                    fpp_no = str(row.get('FPP_NO', '')).strip()
                    fpp_no = ''.join(filter(str.isdigit, fpp_no))
                    if not fpp_no or fpp_no == '0':
                        fpp_no = '000000'
                    else:
                        fpp_no = fpp_no.zfill(6)
                    
                    name = str(row.get('NAME', '')).upper()
                    
                    cell_no = str(row.get('CELL_NO', row.get('CELL NO', row.get('CELL_NO\xa0', '')))).strip()
                    cell_no = ''.join(filter(str.isdigit, cell_no))
                    if not cell_no or cell_no == '0':
                        cell_no = 'NOT AVAILABLE'
                    
                    address = str(row.get('ADDRESS', '')).upper()
                    dor = dor_normalizer(row.get('DOR', '')) or ''
                    nomination = str(row.get('NOMINATION', '')).strip()
                    zone = str(row.get('Zone', row.get('ZONE', ''))).upper()
                    
                    conn.execute('''
                        INSERT OR REPLACE INTO family_protection 
                        (CODE_NO, MEMBER_NO, FPP_NO, NAME, CELL_NO, ADDRESS, DOR, NOMINATION, ZONE)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                    ''', (code, member_no, fpp_no, name, cell_no, address, dor, nomination, zone))
                    count += 1
                conn.commit()
            print(f"Imported {count} family protection records")
        except Exception as e:
            print(f"Error importing family protection: {e}")
            traceback.print_exc()

    sync_family_records_from_members()
    sync_member_records_from_family()

# Initialize database on first run
if not os.path.exists(DB_PATH):
    print("Creating new database...")
    init_db()
    ensure_db_schema()
    import_from_excel()
else:
    # Ensure urgent_messages table exists even if database already existed
    try:
        with get_db() as conn:
            conn.execute('''
                CREATE TABLE IF NOT EXISTS urgent_messages (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    title TEXT NOT NULL,
                    content TEXT NOT NULL,
                    date_added TIMESTAMP DEFAULT CURRENT_TIMESTAMP
                )
            ''')
            conn.commit()
            ensure_db_schema()
            cur = conn.cursor()
            cur.execute("SELECT COUNT(*) FROM family_protection")
            family_count = cur.fetchone()[0]
    except:
        pass
    else:
        if family_count == 0 and get_family_excel_files():
            import_from_excel()
        else:
            sync_family_records_from_members()
            sync_member_records_from_family()

# ==================== HELPER FUNCTIONS ====================
def find_photo(code):
    """Find photo for given code"""
    code_str = str(code).zfill(6)
    extensions = ['.jpg', '.jpeg', '.png', '.JPG', '.JPEG', '.PNG']
    
    for ext in extensions:
        filename = f"{code_str}{ext}"
        filepath = os.path.join(PHOTO_FOLDER, filename)
        if os.path.exists(filepath):
            return filename
    
    try:
        code_without_zeros = str(int(code_str))
        for ext in extensions:
            filename = f"{code_without_zeros}{ext}"
            filepath = os.path.join(PHOTO_FOLDER, filename)
            if os.path.exists(filepath):
                return filename
    except:
        pass
    return None

def allowed_file(filename, allowed_set):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in allowed_set

def allowed_document_file(filename):
    return allowed_file(filename, app.config['ALLOWED_DOCUMENT_EXTENSIONS'])

def allowed_gallery_file(filename):
    return allowed_file(filename, app.config['ALLOWED_GALLERY_EXTENSIONS'])

def normalize_dor_mm_yy(date_str):
    """Return DOR in MM-YY format, or None if invalid."""
    if date_str is None:
        return ""

    raw_value = str(date_str).strip()
    if not raw_value or raw_value.upper() == "N/A":
        return ""

    normalized_input = raw_value.replace("/", "-")
    formats = [
        "%m-%y",
        "%m-%Y",
        "%Y-%m-%d",
        "%Y-%m-%d %H:%M:%S",
        "%d-%m-%Y",
        "%d-%m-%y",
        "%m-%d-%Y",
    ]

    for fmt in formats:
        try:
            return datetime.strptime(normalized_input, fmt).strftime("%m-%y")
        except ValueError:
            continue

    try:
        return datetime.fromisoformat(raw_value).strftime("%m-%y")
    except ValueError:
        return None

def format_date_mmm_yyyy(date_str):
    formatted = normalize_dor_mm_yy(date_str)
    return formatted if formatted else "N/A"

def mask_nomination(value):
    """Mask nomination details for public display."""
    if not value or str(value).strip() in ["", "N/A", "NOT AVAILABLE"]:
        return "Nomination not Recorded"
    return "Nomination is Available"

def normalize_numeric_text(value, width=None):
    """Keep digits only and optionally left-pad with zeros."""
    digits = ''.join(filter(str.isdigit, str(value or '').strip()))
    if not digits:
        return ""
    return digits.zfill(width) if width else digits

def merge_family_with_member_data(family_row, member_row):
    """Fill missing family-protection fields from members data when available."""
    family = dict(family_row) if family_row else {}
    member = dict(member_row) if member_row else {}

    if not family:
        return member

    if member:
        if family.get('FPP_NO') in [None, '', '000000']:
            family['FPP_NO'] = member.get('FPP_NO') or family.get('FPP_NO')

        if family.get('MEMBER_NO') in [None, '', 'NOT AVAILABLE']:
            family['MEMBER_NO'] = member.get('MEMBER_NO') or family.get('MEMBER_NO')

        if not str(family.get('ADDRESS', '')).strip():
            family['ADDRESS'] = member.get('ADDRESS') or family.get('ADDRESS')

        family_cell = str(family.get('CELL_NO', '')).strip()
        if family_cell in ['', 'NOT AVAILABLE', '0']:
            fallback_cell = member.get('CELL_NO') or member.get('MOBILE')
            if fallback_cell and str(fallback_cell).strip() not in ['', 'NOT AVAILABLE', '0']:
                family['CELL_NO'] = fallback_cell

        if not str(family.get('NAME', '')).strip():
            family['NAME'] = member.get('NAME') or family.get('NAME')

    return family

def merge_member_with_family_data(member_row, family_row):
    """Fill missing member fields from family-protection data when available."""
    member = dict(member_row) if member_row else {}
    family = dict(family_row) if family_row else {}

    if not member:
        return family

    if family:
        if member.get('FPP_NO') in [None, '', '000000']:
            member['FPP_NO'] = family.get('FPP_NO') or member.get('FPP_NO')

        if not str(member.get('ADDRESS', '')).strip():
            member['ADDRESS'] = family.get('ADDRESS') or member.get('ADDRESS')

        member_mobile = str(member.get('MOBILE', '')).strip()
        if member_mobile in ['', 'NOT AVAILABLE', '0']:
            fallback_mobile = family.get('CELL_NO')
            if fallback_mobile and str(fallback_mobile).strip() not in ['', 'NOT AVAILABLE', '0']:
                member['MOBILE'] = fallback_mobile

        member_cell = str(member.get('CELL_NO', '')).strip()
        if member_cell in ['', 'NOT AVAILABLE', '0']:
            fallback_cell = family.get('CELL_NO') or member.get('MOBILE')
            if fallback_cell and str(fallback_cell).strip() not in ['', 'NOT AVAILABLE', '0']:
                member['CELL_NO'] = fallback_cell

        if family.get('DOR'):
            member['RETIREMENT_DATE'] = format_date_mmm_yyyy(family.get('DOR'))

        if family.get('ZONE'):
            member['ZONE'] = family.get('ZONE')

    return member

# ==================== CONTEXT PROCESSORS ====================
@app.context_processor
def utility_processor():
    return dict(os=os)

@app.context_processor
def inject_app():
    return dict(app=app)

@app.context_processor
def inject_gallery_info():
    try:
        gallery_folder = app.config['PHOTO_GALLERY_FOLDER']
        photo_count = len([f for f in os.listdir(gallery_folder) if allowed_gallery_file(f)]) if os.path.exists(gallery_folder) else 0
        return dict(gallery_photo_count=photo_count)
    except:
        return dict(gallery_photo_count=0)

@app.context_processor
def inject_logo():
    logo_path = os.path.join('static', 'logo')
    logo_url = None
    if os.path.exists(logo_path):
        logo_files = [f for f in os.listdir(logo_path) if f.lower().endswith(('.png', '.jpg', '.jpeg', '.gif', '.svg'))]
        if logo_files:
            logo_url = url_for('static', filename=f'logo/{logo_files[0]}')
    return dict(logo_url=logo_url)

# ==================== ROUTES ====================
@app.route("/")
def home():
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("SELECT COUNT(*) FROM members")
        members_count = cur.fetchone()[0]
        cur.execute("SELECT COUNT(*) FROM family_protection")
        family_count = cur.fetchone()[0]
        # Fetch urgent messages
        cur.execute("SELECT id, title, content, date_added FROM urgent_messages ORDER BY date_added DESC")
        urgent_messages = cur.fetchall()
    documents_count = len(os.listdir(app.config['DOCUMENT_FOLDER'])) if os.path.exists(app.config['DOCUMENT_FOLDER']) else 0
    return render_template("index.html", 
                         members_count=members_count,
                         family_count=family_count,
                         documents_count=documents_count,
                         urgent_messages=urgent_messages)

@app.route("/members")
def members():
    return render_template("members.html")

@app.route("/family-protection")
def family_protection():
    return render_template("family_protection.html")

@app.route("/membership-form")
def membership_form():
    return render_template("membership_form.html")

@app.route("/applications")
def view_applications():
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("SELECT * FROM applications ORDER BY id DESC")
        rows = cur.fetchall()
        applications = [dict(row) for row in rows]
    return render_template("applications.html", applications=applications)

@app.route("/submit-membership", methods=['POST'])
def submit_membership():
    try:
        name = request.form.get('name', '').strip().upper()
        code_no = request.form.get('codeNo', '').strip()
        address = request.form.get('address', '').strip().upper()
        nominee_name = request.form.get('nomineeName', '').strip().upper()
        retirement_date = request.form.get('retirementDate', '').strip()
        account_number = request.form.get('accountNumber', '').strip()

        if not all([name, code_no, address, nominee_name, retirement_date, account_number]):
            return jsonify({'success': False, 'message': 'ALL FIELDS ARE REQUIRED'}), 400

        if not (code_no.isdigit() and len(code_no) <= 6):
            return jsonify({'success': False, 'message': 'CODE NO. MUST BE UP TO 6 DIGITS'}), 400
        code_no_formatted = code_no.zfill(6)

        if not (account_number.isdigit() and len(account_number) <= 16):
            return jsonify({'success': False, 'message': 'ACCOUNT NUMBER MUST BE UP TO 16 DIGITS'}), 400
        account_number_formatted = account_number.zfill(16)

        if retirement_date:
            try:
                day, month, year = retirement_date.split('-')
                month_names = ['JAN', 'FEB', 'MAR', 'APR', 'MAY', 'JUN',
                               'JUL', 'AUG', 'SEP', 'OCT', 'NOV', 'DEC']
                month_name = month_names[int(month)-1]
                retirement_date_formatted = f"{month_name}-{year}"
            except:
                return jsonify({'success': False, 'message': 'INVALID DATE FORMAT. USE DD-MM-YYYY'}), 400
        else:
            retirement_date_formatted = ""

        photo_filename = None
        if 'photo' in request.files:
            photo = request.files['photo']
            if photo and photo.filename:
                if allowed_file(photo.filename, app.config['ALLOWED_EXTENSIONS']):
                    ext = photo.filename.rsplit('.', 1)[1].lower()
                    photo_filename = f"{code_no_formatted}.{ext}"
                    photo_path = os.path.join(app.config['UPLOAD_FOLDER'], photo_filename)
                    counter = 1
                    while os.path.exists(photo_path):
                        photo_filename = f"{code_no_formatted}_{counter}.{ext}"
                        photo_path = os.path.join(app.config['UPLOAD_FOLDER'], photo_filename)
                        counter += 1
                    photo.save(photo_path)
                else:
                    return jsonify({'success': False, 'message': 'INVALID FILE TYPE'}), 400

        application_id = f"JKBP{datetime.now().strftime('%y%m%d')}{code_no_formatted}"
        submission_date = datetime.now().strftime('%d:%m:%y')

        with get_db() as conn:
            conn.execute('''
                INSERT INTO applications
                (APPLICATION_ID, SUBMISSION_DATE, NAME, CODE_NO, ADDRESS,
                 NOMINEE_NAME, RETIREMENT_DATE, ACCOUNT_NO, PHOTO_FILENAME, STATUS)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ''', (application_id, submission_date, name, code_no_formatted, address,
                  nominee_name, retirement_date_formatted, account_number_formatted,
                  photo_filename, 'PENDING'))
            conn.commit()

        return jsonify({'success': True, 'message': 'APPLICATION SUBMITTED SUCCESSFULLY!', 
                       'application_id': application_id})
    except Exception as e:
        print(f"ERROR: {str(e)}")
        return jsonify({'success': False, 'message': f'SERVER ERROR: {str(e)}'}), 500

@app.route("/search")
def search():
    try:
        query = request.args.get("query", "").strip().upper()
        if not query:
            return jsonify({"status": "error", "message": "PLEASE ENTER CODE NO OR NAME"})

        normalized_code = ''.join(filter(str.isdigit, query))
        normalized_code = normalized_code.zfill(6) if normalized_code else query

        with get_db() as conn:
            cur = conn.cursor()
            cur.execute('''
                SELECT * FROM members
                WHERE CODE_NO = ?
                   OR CODE_NO LIKE ?
                   OR MEMBER_NO = ?
                   OR MEMBER_NO LIKE ?
                   OR FPP_NO = ?
                   OR FPP_NO LIKE ?
                   OR NAME LIKE ?
                LIMIT 1
            ''', (
                normalized_code,
                f"%{query}%",
                normalized_code,
                f"%{query}%",
                normalized_code,
                f"%{query}%",
                f"%{query}%"
            ))
            row = cur.fetchone()
            
            if not row:
                cur.execute('''
                    SELECT * FROM family_protection
                    WHERE CODE_NO = ?
                       OR CODE_NO LIKE ?
                       OR MEMBER_NO = ?
                       OR MEMBER_NO LIKE ?
                       OR FPP_NO = ?
                       OR FPP_NO LIKE ?
                       OR NAME LIKE ?
                    LIMIT 1
                ''', (
                    normalized_code,
                    f"%{query}%",
                    normalized_code,
                    f"%{query}%",
                    normalized_code,
                    f"%{query}%",
                    f"%{query}%"
                ))
                family_row = cur.fetchone()
                if not family_row:
                    return jsonify({"status": "not found", "query": query})

                raw_member = {}
                member = dict(family_row)
                code = member.get('CODE_NO')
            else:
                raw_member = dict(row)
                code = raw_member.get('CODE_NO')
                cur.execute('SELECT * FROM family_protection WHERE CODE_NO = ? LIMIT 1', (code,))
                family_row = cur.fetchone()
                member = merge_member_with_family_data(raw_member, family_row)
                code = member.get('CODE_NO')

            photo = find_photo(code)
            retirement_date = member.get('RETIREMENT_DATE')
            if not retirement_date and member.get('DOR'):
                retirement_date = format_date_mmm_yyyy(member.get('DOR'))

            mobile_contact = member.get('MOBILE') or member.get('CELL_NO') or 'NOT AVAILABLE'
            best_contact = member.get('CELL_NO') or member.get('MOBILE') or 'NOT AVAILABLE'
            
            return jsonify({
                "status": "found",
                "code": code,
                "name": member.get('NAME', 'N/A'),
                "address": member.get('ADDRESS', 'N/A'),
                "mobile": mobile_contact,
                "cell_no": best_contact,
                "member no": member.get('MEMBER_NO', 'NOT AVAILABLE'),
                "fpp_no": member.get('FPP_NO', 'NOT AVAILABLE'),
                "retirement_date": retirement_date or 'N/A',
                "zone": member.get('ZONE', 'N/A'),
                "photo": f"/static/photos/{photo}" if photo else None,
                "total_found": 1
            })
    except Exception as e:
        print(f"ERROR IN SEARCH: {str(e)}")
        traceback.print_exc()
        return jsonify({"status": "error", "message": "SERVER ERROR OCCURRED"}), 500

@app.route("/search-family")
def search_family():
    try:
        query = request.args.get("query", "").strip().upper()
        if not query:
            return jsonify({"status": "error", "message": "PLEASE ENTER CODE NO"})

        normalized_code = ''.join(filter(str.isdigit, query))
        normalized_code = normalized_code.zfill(6) if normalized_code else query

        with get_db() as conn:
            cur = conn.cursor()
            cur.execute('''
                SELECT * FROM family_protection
                WHERE CODE_NO = ? OR CODE_NO LIKE ?
                LIMIT 1
            ''', (normalized_code, f"%{query}%",))
            row = cur.fetchone()
            
            if not row:
                return jsonify({"status": "not found", "query": query})
            
            family_member = dict(row)
            code = family_member.get('CODE_NO')
            cur.execute('SELECT * FROM members WHERE CODE_NO = ? LIMIT 1', (code,))
            member_row = cur.fetchone()
            member = merge_family_with_member_data(family_member, member_row)
            photo = find_photo(code)
            
            return jsonify({
                "status": "found",
                "code": code,
                "name": member.get('NAME', 'N/A'),
                "fpp_no": member.get('FPP_NO', '000000'),
                "cell_no": member.get('CELL_NO', 'NOT AVAILABLE'),
                "address": member.get('ADDRESS', 'N/A'),
                "zone": member.get('ZONE', 'N/A'),
                "dor": format_date_mmm_yyyy(member.get('DOR', 'N/A')),
                "nomination": mask_nomination(member.get('NOMINATION', 'N/A')),
                "photo": f"/static/photos/{photo}" if photo else None
            })
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

@app.route("/member/<code>")
def member_details(code):
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute('''
            SELECT * FROM members WHERE CODE_NO = ?
        ''', (code,))
        row = cur.fetchone()
        if not row:
            return "Member not found", 404
        member = dict(row)
    
    photo = find_photo(code)
    member['photo_url'] = f"/static/photos/{photo}" if photo else None
    
    if member.get('MEMBER_NO') in [None, '000000', '']:
        member['MEMBER_NO'] = 'NOT AVAILABLE'
    if member.get('FPP_NO') in [None, '000000', '']:
        member['FPP_NO'] = 'NOT AVAILABLE'
    
    return render_template("member_details.html", member=member)

# ==================== ADMIN ROUTES ====================
@app.route("/admin", methods=["GET", "POST"])
def admin_login():
    if request.method == "POST":
        user = request.form["username"]
        pwd = request.form["password"]
        if user == ADMIN_USER and pwd == ADMIN_PASS:
            session["admin"] = True
            return redirect(url_for("admin_dashboard"))
        else:
            return render_template("admin_login.html", error="Invalid Credentials")
    return render_template("admin_login.html")

@app.route("/upload", methods=["GET", "POST"])
def upload_document():
    if not session.get("admin"):
        return redirect(url_for("admin_login"))
    if request.method == "POST":
        file = request.files["file"]
        if file and file.filename:
            if allowed_document_file(file.filename):
                filename = secure_filename(file.filename)
                name, ext = os.path.splitext(filename)
                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                filename = f"{name}_{timestamp}{ext}"
                file.save(os.path.join(app.config["DOCUMENT_FOLDER"], filename))
                return render_template("upload.html", success="File Uploaded Successfully")
            else:
                return render_template("upload.html", error="Invalid file type")
    return render_template("upload.html")

@app.route("/documents")
def documents():
    files = os.listdir(app.config["DOCUMENT_FOLDER"])
    files.sort(reverse=True)
    return render_template("documents.html", files=files)

@app.route("/download/<filename>")
def download_document(filename):
    return send_from_directory(app.config["DOCUMENT_FOLDER"], filename)

@app.route("/delete/<filename>", methods=["POST"])
def delete_document(filename):
    if not session.get("admin"):
        return redirect(url_for("admin_login"))
    try:
        file_path = os.path.join(app.config["DOCUMENT_FOLDER"], filename)
        if os.path.exists(file_path):
            os.remove(file_path)
            return jsonify({"success": True})
        return jsonify({"success": False}), 404
    except Exception as e:
        return jsonify({"success": False, "message": str(e)}), 500

@app.route("/logout")
def logout():
    session.pop("admin", None)
    return redirect(url_for("admin_login"))

# ==================== GALLERY ROUTES ====================
@app.route("/gallery")
def photo_gallery():
    return render_template("gallery.html")

@app.route("/api/gallery/photos")
def get_gallery_photos():
    try:
        gallery_folder = app.config['PHOTO_GALLERY_FOLDER']
        photos = []
        if os.path.exists(gallery_folder):
            for filename in os.listdir(gallery_folder):
                if allowed_gallery_file(filename):
                    file_path = os.path.join(gallery_folder, filename)
                    stat = os.stat(file_path)
                    photos.append({
                        'filename': filename,
                        'url': f'/static/gallery/{filename}',
                        'uploaded': datetime.fromtimestamp(stat.st_ctime).strftime('%Y-%m-%d %H:%M')
                    })
            photos.sort(key=lambda x: x['uploaded'], reverse=True)
        return jsonify({'success': True, 'photos': photos})
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route("/gallery/upload", methods=['POST'])
def upload_gallery_photo():
    if not session.get("admin"):
        return jsonify({'success': False, 'message': 'Unauthorized'}), 401
    try:
        if 'photos' not in request.files:
            return jsonify({'success': False, 'message': 'No photos'}), 400
        files = request.files.getlist('photos')
        uploaded = []
        for file in files:
            if file and allowed_gallery_file(file.filename):
                filename = secure_filename(file.filename)
                timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                name, ext = os.path.splitext(filename)
                new_name = f"{name}_{timestamp}{ext}"
                file.save(os.path.join(app.config['PHOTO_GALLERY_FOLDER'], new_name))
                uploaded.append(new_name)
        return jsonify({'success': True, 'uploaded': uploaded})
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route("/gallery/delete/<filename>", methods=['POST'])
def delete_gallery_photo(filename):
    if not session.get("admin"):
        return jsonify({'success': False, 'message': 'Unauthorized'}), 401
    try:
        file_path = os.path.join(app.config['PHOTO_GALLERY_FOLDER'], filename)
        if os.path.exists(file_path):
            os.remove(file_path)
            return jsonify({'success': True})
        return jsonify({'success': False}), 404
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)}), 500

@app.route("/contact")
def contact():
    return render_template("contact.html")

@app.route("/trust-members")
def trust_members():
    return render_template("trust_members.html")

@app.route("/error")
def error():
    return render_template("error.html", error=request.args.get('error', 'Unknown error'))

@app.route('/static/logo/<path:filename>')
def serve_logo(filename):
    return send_from_directory('static/logo', filename)

@app.route('/static/uploads/<path:filename>')
def serve_upload(filename):
    return send_from_directory('static/uploads', filename)

# ==================== APPLICATION VARIABLE ====================
application = app

# ==================== URGENT MESSAGES ADMIN ROUTES ====================
@app.route("/admin/urgent", methods=["GET", "POST"])
def admin_urgent():
    if not session.get("admin"):
        return redirect(url_for("admin_login"))
    
    if request.method == "POST":
        title = request.form.get("title", "").strip()
        content = request.form.get("content", "").strip()
        if title and content:
            with get_db() as conn:
                conn.execute("INSERT INTO urgent_messages (title, content) VALUES (?, ?)", (title, content))
                conn.commit()
            return redirect(url_for("admin_urgent"))
        else:
            error = "Please fill both title and content."
            # fall through to show form with error
    else:
        error = None
    
    # Fetch all messages for display
    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("SELECT id, title, content, date_added FROM urgent_messages ORDER BY date_added DESC")
        messages = cur.fetchall()

    error_html = f'<p style="color:red;">{error}</p>' if error else ''
    if messages:
        messages_html = ''.join(
            """
            <div class="message">
                <strong>{title}</strong> <small>({date_added})</small>
                <a href="/admin/urgent/delete/{id}" class="delete" onclick="return confirm('Delete this message?');">Delete</a>
                <p>{content}</p>
            </div>
            """.format(
                title=msg["title"],
                date_added=msg["date_added"],
                id=msg["id"],
                content=msg["content"],
            )
            for msg in messages
        )
    else:
        messages_html = '<p>No messages yet.</p>'
    
    # Simple inline HTML form (no separate template needed)
    return f'''
    <!DOCTYPE html>
    <html>
    <head>
        <title>Manage Urgent Messages</title>
        <style>
            body {{ font-family: Arial; margin: 40px; background: #f0f0f0; }}
            .container {{ max-width: 800px; margin: auto; background: white; padding: 20px; border-radius: 10px; }}
            input, textarea {{ width: 100%; padding: 8px; margin: 5px 0 15px; }}
            button {{ background: #007bff; color: white; padding: 10px 20px; border: none; cursor: pointer; }}
            .message {{ border: 1px solid #ddd; margin: 10px 0; padding: 10px; border-radius: 5px; }}
            .delete {{ color: red; text-decoration: none; margin-left: 15px; }}
            hr {{ margin: 20px 0; }}
        </style>
    </head>
    <body>
        <div class="container">
            <h2>Add New Urgent Message</h2>
            {error_html}
            <form method="POST">
                <label>Title:</label>
                <input type="text" name="title" required>
                <label>Content:</label>
                <textarea name="content" rows="4" required></textarea>
                <button type="submit">Add Message</button>
            </form>
            <hr>
            <h3>Existing Messages</h3>
            {messages_html}
            <p><a href="/admin/dashboard">Back to Dashboard</a></p>
        </div>
    </body>
    </html>
    '''

@app.route("/admin/urgent/delete/<int:id>")
def delete_urgent(id):
    if not session.get("admin"):
        return redirect(url_for("admin_login"))
    with get_db() as conn:
        conn.execute("DELETE FROM urgent_messages WHERE id = ?", (id,))
        conn.commit()
    return redirect(url_for("admin_urgent"))

# ==================== RUN ====================
@app.route("/download-applications")
def download_applications():
    if not session.get('admin'):
        return redirect(url_for('admin_login'))
    try:
        import pandas as pd
        from io import BytesIO
        from flask import send_file
        from openpyxl.utils import get_column_letter
        from openpyxl.styles import Alignment, Font
        
        with get_db() as conn:
            cur = conn.cursor()
            cur.execute("SELECT * FROM applications ORDER BY id DESC")
            rows = cur.fetchall()
            apps = [dict(row) for row in rows]
        
        if not apps:
            return "No applications", 404
        
        df = pd.DataFrame(apps)
        
        # Format CODE_NO to 6 digits with leading zeros
        if 'CODE_NO' in df.columns:
            df['CODE_NO'] = df['CODE_NO'].apply(lambda x: str(x).zfill(6) if x and x != 'None' else '')
        
        # Format ACCOUNT_NO to 16 digits with leading zeros
        if 'ACCOUNT_NO' in df.columns:
            df['ACCOUNT_NO'] = df['ACCOUNT_NO'].apply(lambda x: str(x).zfill(16) if x and x != 'None' else '')
        
        # Convert text columns to uppercase
        for col in ['NAME', 'ADDRESS', 'NOMINEE_NAME', 'STATUS']:
            if col in df.columns:
                df[col] = df[col].apply(lambda x: str(x).upper() if x else '')
        
        # Rename columns
        df = df.rename(columns={
            'APPLICATION_ID': 'Application ID',
            'SUBMISSION_DATE': 'Submission Date',
            'NAME': 'Name',
            'CODE_NO': 'Code No',
            'ADDRESS': 'Address',
            'NOMINEE_NAME': 'Nominee Name',
            'RETIREMENT_DATE': 'Retirement Date',
            'ACCOUNT_NO': 'Account No',
            'STATUS': 'Status'
        })
        
        # Select and order columns
        display_columns = ['Application ID', 'Submission Date', 'Name', 'Code No', 
                          'Address', 'Nominee Name', 'Retirement Date', 'Account No', 'Status']
        df = df[[col for col in display_columns if col in df.columns]]
        
        # Create Excel file with auto-fit columns
        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='Applications', index=False)
            
            # Auto-fit columns
            worksheet = writer.sheets['Applications']
            
            # Set header font and alignment
            header_font = Font(bold=True)
            for cell in worksheet[1]:
                cell.font = header_font
                cell.alignment = Alignment(horizontal='center', vertical='center')
            
            # Auto-fit all columns
            for column in worksheet.columns:
                max_length = 0
                column_letter = get_column_letter(column[0].column)
                for cell in column:
                    try:
                        if cell.value:
                            cell_length = len(str(cell.value))
                            if cell_length > max_length:
                                max_length = cell_length
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                worksheet.column_dimensions[column_letter].width = adjusted_width
        
        output.seek(0)
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        return send_file(
            output, 
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True, 
            download_name=f"membership_applications_{timestamp}.xlsx"
        )
        
    except Exception as e:
        print(f"Error: {e}")
        return f"Error: {str(e)}", 500

@app.route("/send-message", methods=['POST'])
def send_message():
    try:
        data = request.get_json()
        name = data.get('name', '')
        email = data.get('email', '')
        phone = data.get('phone', '')
        message = data.get('message', '')
        
        # Here you can add email sending logic
        # For now, we'll just log the message and return success
        print(f"New message from {name} ({email}): {message}")
        
        return jsonify({
            'success': True,
            'message': 'Thank you for contacting us! We will get back to you soon.'
        })
    except Exception as e:
        print(f"Error sending message: {e}")
        return jsonify({
            'success': False,
            'message': 'Failed to send message. Please try again later.'
        }), 500

# ==================== ADDITIONAL ADMIN ROUTES ====================

@app.route("/admin/dashboard")
def admin_dashboard():
    if not session.get("admin"):
        return redirect(url_for("admin_login"))
    
    conn = get_db()
    cur = conn.cursor()
    cur.execute("SELECT COUNT(*) FROM members")
    members_count = cur.fetchone()[0]
    cur.execute("SELECT COUNT(*) FROM family_protection")
    family_count = cur.fetchone()[0]
    conn.close()
    
    # Count documents in folder
    doc_folder = app.config.get('DOCUMENT_FOLDER', os.path.join(BASE_DIR, 'static', 'documents'))
    documents_count = len(os.listdir(doc_folder)) if os.path.exists(doc_folder) else 0
    
    return render_template("admin_dashboard.html", 
                           members_count=members_count,
                           family_count=family_count,
                           documents_count=documents_count)

@app.route("/admin/members")
def admin_member_list():
    if not session.get("admin"):
        return redirect(url_for("admin_login"))
    
    conn = get_db()
    cur = conn.cursor()
    cur.execute("SELECT * FROM members ORDER BY CODE_NO")
    members = cur.fetchall()
    conn.close()
    
    member_list = []
    for m in members:
        member_list.append({
            'id': m[0],
            'CODE_NO': m[1],
            'MEMBER_NO': m[2],
            'FPP_NO': m[3],
            'NAME': m[4],
            'ADDRESS': m[5],
            'MOBILE': m[6],
            'CELL_NO': m[7]
        })
    
    return render_template("admin_member_list.html", members=member_list)

@app.route("/admin/add-member", methods=["GET", "POST"])
def add_member():
    if not session.get("admin"):
        return redirect(url_for("admin_login"))
    
    if request.method == "POST":
        code_no = ''.join(filter(str.isdigit, request.form.get("code", "").strip())).zfill(6)
        member_no = ''.join(filter(str.isdigit, request.form.get("member_no", "").strip()))
        fpp_no = ''.join(filter(str.isdigit, request.form.get("fpp_no", "").strip()))
        name = request.form.get("name", "").upper()
        address = request.form.get("address", "").upper()
        cell_no = ''.join(filter(str.isdigit, request.form.get("cell_no", "").strip()))
        mobile = cell_no

        member_no = member_no.zfill(6) if member_no else ""
        fpp_no = fpp_no.zfill(6) if fpp_no else ""
        
        conn = get_db()
        cur = conn.cursor()
        try:
            cur.execute("""
                INSERT INTO members (CODE_NO, MEMBER_NO, FPP_NO, NAME, ADDRESS, MOBILE, CELL_NO)
                VALUES (?, ?, ?, ?, ?, ?, ?)
            """, (code_no, member_no, fpp_no, name, address, mobile, cell_no))
            conn.commit()
        except Exception as e:
            conn.close()
            return f"Error: {e}"
        conn.close()
        sync_family_records_from_members()
        sync_member_records_from_family()
        
        return redirect(url_for("admin_member_list"))
    
    return render_template("admin_add_member.html")

@app.route("/admin/edit/<code>", methods=["GET", "POST"])
def edit_member(code):
    if not session.get("admin"):
        return redirect(url_for("admin_login"))
    
    conn = get_db()
    cur = conn.cursor()
    
    if request.method == "POST":
        member_no = ''.join(filter(str.isdigit, request.form.get("member_no", "").strip()))
        fpp_no = ''.join(filter(str.isdigit, request.form.get("fpp_no", "").strip()))
        name = request.form.get("name", "").upper()
        address = request.form.get("address", "").upper()
        cell_no = ''.join(filter(str.isdigit, request.form.get("cell_no", "").strip()))
        mobile = cell_no

        member_no = member_no.zfill(6) if member_no else ""
        fpp_no = fpp_no.zfill(6) if fpp_no else ""
        
        cur.execute("""
            UPDATE members
            SET MEMBER_NO=?, FPP_NO=?, NAME=?, ADDRESS=?, MOBILE=?, CELL_NO=?
            WHERE CODE_NO=?
        """, (member_no, fpp_no, name, address, mobile, cell_no, code))
        conn.commit()
        conn.close()
        sync_family_records_from_members()
        sync_member_records_from_family()
        return redirect(url_for("admin_member_list"))
    
    cur.execute("SELECT * FROM members WHERE CODE_NO=?", (code,))
    member = cur.fetchone()
    conn.close()
    
    if not member:
        return "Member not found"
    
    member_dict = {
        'CODE_NO': member['CODE_NO'],
        'MEMBER_NO': member['MEMBER_NO'],
        'FPP_NO': member['FPP_NO'],
        'NAME': member['NAME'],
        'ADDRESS': member['ADDRESS'],
        'MOBILE': member['MOBILE'],
        'CELL_NO': member['CELL_NO']
    }
    
    return render_template("admin_edit_member.html", member=member_dict)

@app.route("/admin/delete/<code>")
def delete_member(code):
    if not session.get("admin"):
        return redirect(url_for("admin_login"))
    
    conn = get_db()
    cur = conn.cursor()
    cur.execute("DELETE FROM members WHERE CODE_NO=?", (code,))
    conn.commit()
    conn.close()
    
    return redirect(url_for("admin_member_list"))

@app.route("/admin/upload-photo", methods=["GET", "POST"])
def upload_photo():
    if not session.get("admin"):
        return redirect(url_for("admin_login"))
    
    if request.method == "POST":
        file = request.files.get("photo")
        code = request.form.get("code", "").strip()
        
        if file and file.filename:
            photo_path = os.path.join(BASE_DIR, 'static', 'photos')
            os.makedirs(photo_path, exist_ok=True)
            file.save(os.path.join(photo_path, f"{code}.jpg"))
            return "Photo uploaded successfully!"
    
    return render_template("admin_upload_photo.html")

@app.route("/admin/logout")
def admin_logout():
    session.pop("admin", None)
    return redirect(url_for("admin_login"))

# ==================== TEST ROUTES ====================
@app.route("/ping")
def ping():
    return "pong"

@app.route("/check-admin")
def check_admin():
    return "Admin session: " + str(session.get('admin'))

# ==================== FAMILY PROTECTION ADMIN ====================

@app.route("/admin/family-members")
def admin_family_members():
    if not session.get("admin"):
        return redirect(url_for("admin_login"))
    
    conn = get_db()
    cur = conn.cursor()
    cur.execute("SELECT * FROM family_protection ORDER BY CODE_NO")
    members = cur.fetchall()
    conn.close()
    
    member_list = []
    for m in members:
        member_list.append({
            'CODE_NO': m['CODE_NO'],
            'MEMBER_NO': m['MEMBER_NO'],
            'FPP_NO': m['FPP_NO'],
            'NAME': m['NAME'],
            'CELL_NO': m['CELL_NO'],
            'ADDRESS': m['ADDRESS'],
            'DOR': format_date_mmm_yyyy(m['DOR']),
            'ZONE': m['ZONE']
        })
    
    return render_template("admin_family_members.html", members=member_list)

@app.route("/admin/add-family-member", methods=["GET", "POST"])
def add_family_member():
    if not session.get("admin"):
        return redirect(url_for("admin_login"))
    
    error = None
    message = None
    
    if request.method == "POST":
        code_no = normalize_numeric_text(request.form.get("code_no", ""), width=6)
        member_no = normalize_numeric_text(request.form.get("member_no", ""), width=6)
        fpp_no = normalize_numeric_text(request.form.get("fpp_no", ""), width=6)
        name = request.form.get("name", "").upper()
        cell_no = normalize_numeric_text(request.form.get("cell_no", ""))
        address = request.form.get("address", "").upper()
        zone = request.form.get("zone", "").upper()
        raw_dor = request.form.get("dor", "").strip()
        dor = normalize_dor_mm_yy(raw_dor)
        nomination = request.form.get("nomination", "").strip().upper()

        conn = get_db()
        cur = conn.cursor()
        
        # Check if already exists
        cur.execute("SELECT CODE_NO FROM family_protection WHERE CODE_NO=?", (code_no,))
        existing = cur.fetchone()
        
        if existing:
            error = f"Family member with code {code_no} already exists!"
        elif not code_no or not name:
            error = "Code No and Name are required."
        elif raw_dor and dor is None:
            error = "Date of Retirement must be in MM-YY format, for example 04-96."
        else:
            try:
                cur.execute("""
                    INSERT INTO family_protection (CODE_NO, MEMBER_NO, FPP_NO, NAME, CELL_NO, ADDRESS, DOR, NOMINATION, ZONE)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, (code_no, member_no, fpp_no, name, cell_no, address, dor, nomination, zone))
                conn.commit()
                message = f"Family member {name} ({code_no}) added successfully!"
            except Exception as e:
                error = f"Error: {e}"
        
        conn.close()
        
        if message:
            return redirect(url_for("admin_family_members"))
    
    return render_template("admin_add_family.html", error=error, message=message)

@app.route("/admin/delete-family/<code>")
def delete_family_member(code):
    if not session.get("admin"):
        return redirect(url_for("admin_login"))
    
    conn = get_db()
    cur = conn.cursor()
    cur.execute("DELETE FROM family_protection WHERE CODE_NO=?", (code,))
    conn.commit()
    conn.close()
    
    return redirect(url_for("admin_family_members"))

# ========== NEW EDIT ROUTE FOR FAMILY MEMBERS ==========
@app.route("/admin/edit-family/<code>", methods=["GET", "POST"])
def edit_family_member(code):
    if not session.get("admin"):
        return redirect(url_for("admin_login"))
    
    conn = get_db()
    cur = conn.cursor()
    
    if request.method == "POST":
        member_no = normalize_numeric_text(request.form.get("member_no", ""), width=6)
        fpp_no = normalize_numeric_text(request.form.get("fpp_no", ""), width=6)
        name = request.form.get("name", "").upper()
        cell_no = normalize_numeric_text(request.form.get("cell_no", ""))
        address = request.form.get("address", "").upper()
        zone = request.form.get("zone", "").upper()
        raw_dor = request.form.get("dor", "").strip()
        dor = normalize_dor_mm_yy(raw_dor)
        nomination = request.form.get("nomination", "").strip().upper()

        if raw_dor and dor is None:
            conn.close()
            family = {
                'CODE_NO': code,
                'MEMBER_NO': member_no,
                'FPP_NO': fpp_no,
                'NAME': name,
                'CELL_NO': cell_no,
                'ADDRESS': address,
                'ZONE': zone,
                'DOR': raw_dor,
                'NOMINATION': nomination
            }
            return render_template(
                "admin_edit_family.html",
                family=family,
                error="Date of Retirement must be in MM-YY format, for example 04-96."
            ), 400
        
        cur.execute("""
            UPDATE family_protection
            SET MEMBER_NO=?, FPP_NO=?, NAME=?, CELL_NO=?, ADDRESS=?, ZONE=?, DOR=?, NOMINATION=?
            WHERE CODE_NO=?
        """, (member_no, fpp_no, name, cell_no, address, zone, dor, nomination, code))
        conn.commit()
        conn.close()
        return redirect(url_for("admin_family_members"))
    
    cur.execute("SELECT * FROM family_protection WHERE CODE_NO=?", (code,))
    row = cur.fetchone()
    conn.close()
    
    if not row:
        return "Family member not found", 404
    
    family = {
        'CODE_NO': row['CODE_NO'],
        'MEMBER_NO': row['MEMBER_NO'],
        'FPP_NO': row['FPP_NO'],
        'NAME': row['NAME'],
        'CELL_NO': row['CELL_NO'],
        'ADDRESS': row['ADDRESS'],
        'ZONE': row['ZONE'],
        'DOR': normalize_dor_mm_yy(row['DOR']) or '',
        'NOMINATION': row['NOMINATION']
    }
    
    return render_template("admin_edit_family.html", family=family)


if __name__ == "__main__":
    print("\n" + "=" * 60)
    print("JK BANK PENSIONERS APP (SQLite Version)")
    print("=" * 60)

    with get_db() as conn:
        cur = conn.cursor()
        cur.execute("SELECT COUNT(*) FROM members")
        members = cur.fetchone()[0]
        cur.execute("SELECT COUNT(*) FROM family_protection")
        family = cur.fetchone()[0]
        print(f"Members: {members}")
        print(f"Family Protection: {family}")

    print("=" * 60 + "\n")
    app.run(debug=False)
