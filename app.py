"""
App quản lý nhân sự & điền hợp đồng lao động - Trường Yến.
- Nhập thông tin NLĐ -> tự điền vào hợp đồng docx
- Upload file Excel để import hàng loạt
- Quản lý lương, khen thưởng sao, ghi nhận đặc biệt hàng tháng
"""

import os
import json
import uuid
import functools
import hashlib
import time
from datetime import datetime, date
from flask import Flask, render_template, request, send_file, redirect, url_for, session, abort

app = Flask(__name__)
app.secret_key = os.environ.get('SECRET_KEY', 'truongyen-nhansu-2026-secret-key')
app.config['MAX_CONTENT_LENGTH'] = 10 * 1024 * 1024  # Giới hạn upload 10MB
app.config['SESSION_COOKIE_HTTPONLY'] = True  # Chống XSS đánh cắp cookie
app.config['SESSION_COOKIE_SAMESITE'] = 'Lax'  # Chống CSRF cơ bản

# Mật khẩu đăng nhập - đặt qua biến môi trường hoặc mặc định
APP_PASSWORD = os.environ.get('APP_PASSWORD', 'truongyen2026')

# ===== CHỐNG BRUTE-FORCE =====
# Lưu số lần đăng nhập sai theo IP
login_attempts = {}  # {ip: {'count': n, 'locked_until': timestamp}}
MAX_ATTEMPTS = 5  # Tối đa 5 lần sai
LOCK_TIME = 300   # Khóa 5 phút (300 giây)


def check_login_limit(ip):
    """Kiểm tra IP có bị khóa không."""
    info = login_attempts.get(ip, {})
    locked_until = info.get('locked_until', 0)
    if time.time() < locked_until:
        remaining = int(locked_until - time.time())
        return False, remaining
    return True, 0


def record_failed_login(ip):
    """Ghi nhận đăng nhập sai."""
    info = login_attempts.get(ip, {'count': 0, 'locked_until': 0})
    info['count'] = info.get('count', 0) + 1
    if info['count'] >= MAX_ATTEMPTS:
        info['locked_until'] = time.time() + LOCK_TIME
        info['count'] = 0
    login_attempts[ip] = info


def clear_login_attempts(ip):
    """Xóa lịch sử đăng nhập sai khi đăng nhập thành công."""
    login_attempts.pop(ip, None)


def login_required(f):
    """Decorator: bắt buộc đăng nhập trước khi truy cập."""
    @functools.wraps(f)
    def decorated(*args, **kwargs):
        if not session.get('logged_in'):
            return redirect(url_for('login'))
        return f(*args, **kwargs)
    return decorated

@app.after_request
def add_security_headers(response):
    """Thêm các header bảo mật cho mọi response."""
    response.headers['X-Content-Type-Options'] = 'nosniff'
    response.headers['X-Frame-Options'] = 'DENY'  # Chống clickjacking
    response.headers['X-XSS-Protection'] = '1; mode=block'
    response.headers['Referrer-Policy'] = 'strict-origin-when-cross-origin'
    return response


TEMPLATE_PATH = os.path.join(os.path.dirname(__file__), 'hop_dong_mau.docx')
OUTPUT_DIR = os.path.join(os.path.dirname(__file__), 'output')
UPLOAD_DIR = os.path.join(os.path.dirname(__file__), 'uploads')
DATA_FILE = os.path.join(os.path.dirname(__file__), 'employees.json')
os.makedirs(OUTPUT_DIR, exist_ok=True)
os.makedirs(UPLOAD_DIR, exist_ok=True)

FIELD_MAP = {
    'II. BÊN B - BÊN NGƯỜI LAO ĐỘNG': 'ho_ten',
    'Sinh ngày': 'sinh_ngay',
    'Quốc tịch': 'quoc_tich',
    'CCCD/Hộ chiếu số': 'cccd',
    'Ngày cấp/Nơi cấp': 'ngay_noi_cap',
    'Địa chỉ thường trú': 'dia_chi_thuong_tru',
    'Địa chỉ liên hệ': 'dia_chi_lien_he',
    'Điện thoại/Email': 'dien_thoai_email',
    'Số tài khoản ngân hàng': 'so_tai_khoan',
}

REQUIRED_DOCS = [
    'CCCD/CMND (bản sao công chứng)',
    'Sơ yếu lý lịch (có xác nhận)',
    'Giấy khám sức khỏe',
    'Bằng cấp / Chứng chỉ (bản sao)',
    'Ảnh 3x4 (2 tấm)',
    'Sổ hộ khẩu (bản sao)',
    'Giấy xác nhận tình trạng hôn nhân',
    'Số tài khoản ngân hàng',
    'Mã số thuế cá nhân',
    'Sổ BHXH (nếu có)',
]

# Mapping tên cột Excel -> tên field trong app
EXCEL_COL_MAP = {
    'họ và tên': 'ho_ten',
    'ho ten': 'ho_ten',
    'họ tên': 'ho_ten',
    'ho va ten': 'ho_ten',
    'ngày sinh': 'sinh_ngay_raw',
    'ngay sinh': 'sinh_ngay_raw',
    'quốc tịch': 'quoc_tich',
    'quoc tich': 'quoc_tich',
    'cccd': 'cccd',
    'số cccd': 'cccd',
    'so cccd': 'cccd',
    'cmnd': 'cccd',
    'hộ chiếu': 'cccd',
    'ngày cấp / nơi cấp': 'ngay_noi_cap',
    'ngày cấp/nơi cấp': 'ngay_noi_cap',
    'ngay cap / noi cap': 'ngay_noi_cap',
    'ngày cấp': 'ngay_cap',
    'nơi cấp': 'noi_cap',
    'địa chỉ thường trú': 'dia_chi_thuong_tru',
    'dia chi thuong tru': 'dia_chi_thuong_tru',
    'địa chỉ liên hệ': 'dia_chi_lien_he',
    'dia chi lien he': 'dia_chi_lien_he',
    'điện thoại': 'dien_thoai',
    'dien thoai': 'dien_thoai',
    'số điện thoại': 'dien_thoai',
    'email': 'email',
    'số tài khoản ngân hàng': 'so_tai_khoan',
    'so tai khoan': 'so_tai_khoan',
    'tài khoản ngân hàng': 'so_tai_khoan',
    'ngày bắt đầu': 'ngay_bat_dau',
    'ngay bat dau': 'ngay_bat_dau',
    'ngày bắt đầu hđ': 'ngay_bat_dau',
    'ngày kết thúc': 'ngay_ket_thuc',
    'ngay ket thuc': 'ngay_ket_thuc',
    'ngày kết thúc hđ': 'ngay_ket_thuc',
    'loại hợp đồng': 'loai_hop_dong',
    'loai hop dong': 'loai_hop_dong',
    'lương cơ bản': 'luong_co_ban',
    'luong co ban': 'luong_co_ban',
    'lương': 'luong_co_ban',
    'luong': 'luong_co_ban',
}


def load_employees():
    if os.path.exists(DATA_FILE):
        with open(DATA_FILE, 'r', encoding='utf-8') as f:
            return json.load(f)
    return []


def save_employees(employees):
    with open(DATA_FILE, 'w', encoding='utf-8') as f:
        json.dump(employees, f, ensure_ascii=False, indent=2)


def calc_years_of_service(ngay_bat_dau):
    if not ngay_bat_dau:
        return 0
    try:
        start = datetime.strptime(ngay_bat_dau, '%Y-%m-%d').date()
        today = date.today()
        delta = today - start
        years = delta.days / 365.25
        return round(years, 1)
    except ValueError:
        return 0


def fmt_date(raw):
    """Chuyển date sang dd/mm/yyyy, hỗ trợ nhiều format đầu vào."""
    if not raw:
        return ''
    if isinstance(raw, datetime):
        return raw.strftime('%d/%m/%Y')
    if isinstance(raw, date):
        return raw.strftime('%d/%m/%Y')
    raw = str(raw).strip()
    for fmt in ('%Y-%m-%d', '%d/%m/%Y', '%d-%m-%Y', '%Y/%m/%d'):
        try:
            d = datetime.strptime(raw, fmt)
            return d.strftime('%d/%m/%Y')
        except ValueError:
            continue
    return raw


def to_iso_date(raw):
    """Chuyển date sang YYYY-MM-DD cho lưu trữ."""
    if not raw:
        return ''
    if isinstance(raw, (datetime, date)):
        return raw.strftime('%Y-%m-%d')
    raw = str(raw).strip()
    for fmt in ('%Y-%m-%d', '%d/%m/%Y', '%d-%m-%Y', '%Y/%m/%d'):
        try:
            d = datetime.strptime(raw, fmt)
            return d.strftime('%Y-%m-%d')
        except ValueError:
            continue
    return raw


def format_money(value):
    """Format số tiền: 15000000 -> 15.000.000"""
    try:
        num = int(float(str(value).replace('.', '').replace(',', '')))
        return f"{num:,.0f}".replace(',', '.')
    except (ValueError, TypeError):
        return str(value) if value else '0'


def parse_money(value):
    """Parse số tiền từ string: 15.000.000 -> 15000000"""
    if not value:
        return 0
    try:
        cleaned = str(value).replace('.', '').replace(',', '').replace(' ', '')
        return int(float(cleaned))
    except (ValueError, TypeError):
        return 0


def fill_contract(data):
    doc = Document(TEMPLATE_PATH)
    table = doc.tables[1]

    ben_b_found = False
    for row in table.rows:
        cells = row.cells
        if len(cells) >= 2:
            label = cells[0].text.strip()
            if 'BÊN B' in label:
                ben_b_found = True
            if ben_b_found and label in FIELD_MAP:
                field_name = FIELD_MAP[label]
                value = data.get(field_name, '')
                if value:
                    cell = cells[1]
                    for paragraph in cell.paragraphs:
                        for run in paragraph.runs:
                            run.text = ''
                        if paragraph.runs:
                            paragraph.runs[0].text = value
                        elif paragraph.text.strip():
                            paragraph.clear()
                            paragraph.add_run(value)

    ngay_bd = data.get('ngay_bat_dau_fmt', '')
    ngay_kt = data.get('ngay_ket_thuc_fmt', '')
    if ngay_bd:
        for para in doc.paragraphs:
            if 'Từ ngày' in para.text and 'đến ngày' in para.text:
                for run in para.runs:
                    if '……' in run.text and 'Từ' in run.text:
                        run.text = f'Thời hạn của hợp đồng: Từ ngày {ngay_bd} đến ngày {ngay_kt}'
                        break
                    elif '……' in run.text:
                        run.text = run.text.replace('……/……/……', ngay_bd, 1)
                        if '……' in run.text:
                            run.text = run.text.replace('……../……../………', ngay_kt, 1)
                break

    emp_id = data.get('id', 'unknown')
    output_filename = f'hop_dong_{emp_id}.docx'
    output_path = os.path.join(OUTPUT_DIR, output_filename)
    doc.save(output_path)
    return output_path, output_filename


def build_employee_from_form(form):
    """Tạo employee dict từ form data."""
    ngay_bd_raw = form.get('ngay_bat_dau', '')
    ngay_kt_raw = form.get('ngay_ket_thuc', '')
    sinh_ngay_raw = form.get('sinh_ngay_raw', '')

    dien_thoai = form.get('dien_thoai', '').strip()
    email = form.get('email', '').strip()
    dien_thoai_email = dien_thoai
    if email:
        dien_thoai_email += ' / ' + email

    dia_chi_lien_he = form.get('dia_chi_lien_he', '').strip()
    dia_chi_thuong_tru = form.get('dia_chi_thuong_tru', '').strip()
    if not dia_chi_lien_he:
        dia_chi_lien_he = dia_chi_thuong_tru

    giay_to = []
    for i, doc_name in enumerate(REQUIRED_DOCS):
        da_nop = form.get(f'doc_{i}') == 'on'
        giay_to.append({'ten': doc_name, 'da_nop': da_nop})

    luong_co_ban = parse_money(form.get('luong_co_ban', '0'))

    return {
        'id': str(uuid.uuid4())[:8],
        'ho_ten': form.get('ho_ten', '').strip(),
        'sinh_ngay': fmt_date(sinh_ngay_raw),
        'sinh_ngay_raw': sinh_ngay_raw,
        'quoc_tich': form.get('quoc_tich', 'Việt Nam').strip(),
        'cccd': form.get('cccd', '').strip(),
        'ngay_noi_cap': form.get('ngay_noi_cap', '').strip(),
        'dia_chi_thuong_tru': dia_chi_thuong_tru,
        'dia_chi_lien_he': dia_chi_lien_he,
        'dien_thoai': dien_thoai,
        'email': email,
        'dien_thoai_email': dien_thoai_email,
        'so_tai_khoan': form.get('so_tai_khoan', '').strip(),
        'ngay_bat_dau': ngay_bd_raw,
        'ngay_ket_thuc': ngay_kt_raw,
        'ngay_bat_dau_fmt': fmt_date(ngay_bd_raw),
        'ngay_ket_thuc_fmt': fmt_date(ngay_kt_raw),
        'loai_hop_dong': form.get('loai_hop_dong', 'co_thoi_han'),
        'giay_to': giay_to,
        'khen_thuong': [],
        'luong_co_ban': luong_co_ban,
        'luong_hang_thang': [],
        'ngay_tao': datetime.now().strftime('%d/%m/%Y %H:%M'),
    }


def build_employee_from_excel_row(row_data):
    """Tạo employee dict từ 1 dòng Excel đã map."""
    ho_ten = str(row_data.get('ho_ten', '')).strip()
    if not ho_ten:
        return None

    sinh_ngay_raw = row_data.get('sinh_ngay_raw', '')
    ngay_bat_dau = row_data.get('ngay_bat_dau', '')
    ngay_ket_thuc = row_data.get('ngay_ket_thuc', '')

    dien_thoai = str(row_data.get('dien_thoai', '')).strip()
    email = str(row_data.get('email', '')).strip()
    dien_thoai_email = dien_thoai
    if email:
        dien_thoai_email += ' / ' + email

    dia_chi_thuong_tru = str(row_data.get('dia_chi_thuong_tru', '')).strip()
    dia_chi_lien_he = str(row_data.get('dia_chi_lien_he', '')).strip()
    if not dia_chi_lien_he:
        dia_chi_lien_he = dia_chi_thuong_tru

    # Xử lý ngày cấp + nơi cấp (có thể 2 cột riêng hoặc 1 cột gộp)
    ngay_noi_cap = str(row_data.get('ngay_noi_cap', '')).strip()
    if not ngay_noi_cap:
        ngay_cap = str(row_data.get('ngay_cap', '')).strip()
        noi_cap = str(row_data.get('noi_cap', '')).strip()
        parts = [p for p in [fmt_date(ngay_cap), noi_cap] if p]
        ngay_noi_cap = ' - '.join(parts)

    loai_hd = str(row_data.get('loai_hop_dong', '')).strip().lower()
    if 'vô' in loai_hd or 'vo ' in loai_hd or loai_hd == 'vô thời hạn':
        loai_hop_dong = 'vo_thoi_han'
    else:
        loai_hop_dong = 'co_thoi_han'

    luong_co_ban = parse_money(row_data.get('luong_co_ban', 0))

    giay_to = [{'ten': doc_name, 'da_nop': False} for doc_name in REQUIRED_DOCS]

    return {
        'id': str(uuid.uuid4())[:8],
        'ho_ten': ho_ten,
        'sinh_ngay': fmt_date(sinh_ngay_raw),
        'sinh_ngay_raw': to_iso_date(sinh_ngay_raw),
        'quoc_tich': str(row_data.get('quoc_tich', 'Việt Nam')).strip() or 'Việt Nam',
        'cccd': str(row_data.get('cccd', '')).strip(),
        'ngay_noi_cap': ngay_noi_cap,
        'dia_chi_thuong_tru': dia_chi_thuong_tru,
        'dia_chi_lien_he': dia_chi_lien_he,
        'dien_thoai': dien_thoai,
        'email': email,
        'dien_thoai_email': dien_thoai_email,
        'so_tai_khoan': str(row_data.get('so_tai_khoan', '')).strip(),
        'ngay_bat_dau': to_iso_date(ngay_bat_dau),
        'ngay_ket_thuc': to_iso_date(ngay_ket_thuc),
        'ngay_bat_dau_fmt': fmt_date(ngay_bat_dau),
        'ngay_ket_thuc_fmt': fmt_date(ngay_ket_thuc),
        'loai_hop_dong': loai_hop_dong,
        'giay_to': giay_to,
        'khen_thuong': [],
        'luong_co_ban': luong_co_ban,
        'luong_hang_thang': [],
        'ngay_tao': datetime.now().strftime('%d/%m/%Y %H:%M'),
    }


# ==================== ROUTES ====================

@app.route('/login', methods=['GET', 'POST'])
def login():
    error = ''
    ip = request.remote_addr or '0.0.0.0'

    if request.method == 'POST':
        # Kiểm tra IP có bị khóa không
        allowed, remaining = check_login_limit(ip)
        if not allowed:
            minutes = remaining // 60
            seconds = remaining % 60
            error = f'Đã nhập sai quá nhiều lần! Vui lòng thử lại sau {minutes} phút {seconds} giây.'
            return render_template('login.html', error=error)

        password = request.form.get('password', '')
        if password == APP_PASSWORD:
            session['logged_in'] = True
            session.permanent = True  # Session tồn tại theo cấu hình
            clear_login_attempts(ip)
            return redirect(url_for('index'))
        else:
            record_failed_login(ip)
            # Kiểm tra lại xem đã bị khóa chưa
            allowed2, remaining2 = check_login_limit(ip)
            if not allowed2:
                error = f'Đã nhập sai quá {MAX_ATTEMPTS} lần! Tài khoản bị khóa {LOCK_TIME // 60} phút.'
            else:
                info = login_attempts.get(ip, {})
                left = MAX_ATTEMPTS - info.get('count', 0)
                error = f'Sai mật khẩu! Còn {left} lần thử.'

    return render_template('login.html', error=error)


@app.route('/logout')
def logout():
    session.pop('logged_in', None)
    return redirect(url_for('login'))


@app.route('/')
@login_required
def index():
    employees = load_employees()
    for emp in employees:
        emp['so_nam'] = calc_years_of_service(emp.get('ngay_bat_dau', ''))
        submitted = [d for d in emp.get('giay_to', []) if d.get('da_nop')]
        emp['so_giay_to_da_nop'] = len(submitted)
        emp['tong_giay_to'] = len(REQUIRED_DOCS)
        khen_thuong = emp.get('khen_thuong', [])
        emp['tong_sao'] = sum(k.get('so_sao', 0) for k in khen_thuong)
        emp['luong_co_ban_fmt'] = format_money(emp.get('luong_co_ban', 0))
        # Tính tổng lương tháng gần nhất
        luong_ht = emp.get('luong_hang_thang', [])
        if luong_ht:
            latest = luong_ht[-1]
            emp['tong_luong_gan_nhat'] = format_money(latest.get('tong_luong', 0))
            emp['thang_luong_gan_nhat'] = latest.get('thang', '')
        else:
            emp['tong_luong_gan_nhat'] = format_money(emp.get('luong_co_ban', 0))
            emp['thang_luong_gan_nhat'] = ''
    return render_template('index.html', employees=employees, required_docs=REQUIRED_DOCS)


@app.route('/add', methods=['POST'])
@login_required
def add_employee():
    employee = build_employee_from_form(request.form)
    employees = load_employees()
    employees.append(employee)
    save_employees(employees)
    return redirect(url_for('index'))


@app.route('/upload_excel', methods=['POST'])
@login_required
def upload_excel():
    """Upload file Excel để import nhân viên hàng loạt."""
    file = request.files.get('file_excel')
    if not file or not file.filename:
        return redirect(url_for('index'))

    filename = file.filename.lower()
    # Chỉ cho phép file Excel và CSV
    ALLOWED_EXTENSIONS = {'.xlsx', '.xls', '.csv'}
    file_ext = os.path.splitext(filename)[1]
    if file_ext not in ALLOWED_EXTENSIONS:
        return 'Chỉ chấp nhận file Excel (.xlsx, .xls) hoặc CSV (.csv)', 400

    # Đặt tên file an toàn (tránh path traversal)
    safe_name = f"upload_{uuid.uuid4().hex[:8]}{file_ext}"
    filepath = os.path.join(UPLOAD_DIR, safe_name)
    file.save(filepath)

    employees = load_employees()
    count = 0

    try:
        if filename.endswith(('.xlsx', '.xls')):
            from openpyxl import load_workbook
            wb = load_workbook(filepath, data_only=True)
            ws = wb.active

            # Đọc header row
            headers = []
            for cell in ws[1]:
                val = str(cell.value or '').strip().lower()
                headers.append(EXCEL_COL_MAP.get(val, val))

            # Đọc từng dòng dữ liệu
            for row in ws.iter_rows(min_row=2, values_only=True):
                row_data = {}
                for i, val in enumerate(row):
                    if i < len(headers) and val is not None:
                        row_data[headers[i]] = val
                emp = build_employee_from_excel_row(row_data)
                if emp:
                    employees.append(emp)
                    count += 1

        elif filename.endswith('.csv'):
            import csv
            with open(filepath, 'r', encoding='utf-8-sig') as f:
                reader = csv.DictReader(f)
                for raw_row in reader:
                    row_data = {}
                    for col_name, val in raw_row.items():
                        key = EXCEL_COL_MAP.get(col_name.strip().lower(), col_name.strip().lower())
                        row_data[key] = val
                    emp = build_employee_from_excel_row(row_data)
                    if emp:
                        employees.append(emp)
                        count += 1

        save_employees(employees)
    except Exception as e:
        return f'Lỗi đọc file: {e}', 400
    finally:
        if os.path.exists(filepath):
            os.remove(filepath)

    return redirect(url_for('index'))


@app.route('/download_template')
@login_required
def download_template():
    """Tải file Excel mẫu để chị điền."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    wb = Workbook()
    ws = wb.active
    ws.title = 'Danh sách nhân viên'

    headers = [
        'Họ và tên', 'Ngày sinh', 'Quốc tịch', 'CCCD', 'Ngày cấp',
        'Nơi cấp', 'Địa chỉ thường trú', 'Địa chỉ liên hệ',
        'Điện thoại', 'Email', 'Số tài khoản ngân hàng',
        'Ngày bắt đầu', 'Ngày kết thúc', 'Loại hợp đồng', 'Lương cơ bản'
    ]

    header_fill = PatternFill(start_color='1A5276', end_color='1A5276', fill_type='solid')
    header_font = Font(name='Be Vietnam Pro', bold=True, color='FFFFFF', size=11)
    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )

    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = thin_border

    # Dòng ví dụ
    example = [
        'Nguyễn Văn A', '15/03/1995', 'Việt Nam', '030200012345',
        '20/01/2022', 'Cục CS QLHC về TTXH', '123 Lạch Tray, Hải Phòng',
        '', '0912345678', 'nguyenvana@gmail.com', '1234567890 - Vietcombank',
        '01/03/2025', '01/03/2027', 'Có thời hạn', '8000000'
    ]
    example_font = Font(name='Be Vietnam Pro', size=11, color='888888', italic=True)
    for col, val in enumerate(example, 1):
        cell = ws.cell(row=2, column=col, value=val)
        cell.font = example_font
        cell.border = thin_border

    # Điều chỉnh độ rộng cột
    widths = [20, 14, 12, 16, 14, 22, 30, 30, 14, 24, 28, 14, 14, 16, 16]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[chr(64 + i) if i <= 26 else 'A'].width = w

    filepath = os.path.join(OUTPUT_DIR, 'mau_danh_sach_nhan_vien.xlsx')
    wb.save(filepath)
    return send_file(filepath, as_attachment=True, download_name='mau_danh_sach_nhan_vien.xlsx')


@app.route('/download/<emp_id>')
@login_required
def download_contract(emp_id):
    employees = load_employees()
    emp = next((e for e in employees if e['id'] == emp_id), None)
    if not emp:
        return 'Không tìm thấy nhân viên', 404

    output_path, _ = fill_contract(emp)
    ho_ten = emp.get('ho_ten', 'nhan_vien').replace(' ', '_')
    download_name = f'hop_dong_{ho_ten}.docx'
    return send_file(
        output_path, as_attachment=True, download_name=download_name,
        mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document'
    )


@app.route('/delete/<emp_id>', methods=['POST'])
@login_required
def delete_employee(emp_id):
    employees = load_employees()
    employees = [e for e in employees if e['id'] != emp_id]
    save_employees(employees)
    return redirect(url_for('index'))


@app.route('/update_docs/<emp_id>', methods=['POST'])
@login_required
def update_docs(emp_id):
    employees = load_employees()
    emp = next((e for e in employees if e['id'] == emp_id), None)
    if not emp:
        return 'Không tìm thấy', 404
    for i, doc_item in enumerate(emp.get('giay_to', [])):
        doc_item['da_nop'] = request.form.get(f'doc_{emp_id}_{i}') == 'on'
    save_employees(employees)
    return redirect(url_for('index'))


@app.route('/add_star/<emp_id>', methods=['POST'])
@login_required
def add_star(emp_id):
    employees = load_employees()
    emp = next((e for e in employees if e['id'] == emp_id), None)
    if not emp:
        return 'Không tìm thấy', 404

    thang = request.form.get('thang_khen', '').strip()
    so_sao = request.form.get('so_sao', '0').strip()
    ghi_chu = request.form.get('ghi_chu_sao', '').strip()
    try:
        so_sao = int(so_sao)
    except ValueError:
        so_sao = 0

    if so_sao > 0 and thang:
        if 'khen_thuong' not in emp:
            emp['khen_thuong'] = []
        emp['khen_thuong'].append({
            'thang': thang, 'so_sao': so_sao, 'ghi_chu': ghi_chu,
            'ngay_them': datetime.now().strftime('%d/%m/%Y'),
        })
    save_employees(employees)
    return redirect(url_for('index'))


@app.route('/delete_star/<emp_id>/<int:star_idx>', methods=['POST'])
@login_required
def delete_star(emp_id, star_idx):
    employees = load_employees()
    emp = next((e for e in employees if e['id'] == emp_id), None)
    if not emp:
        return 'Không tìm thấy', 404
    khen_thuong = emp.get('khen_thuong', [])
    if 0 <= star_idx < len(khen_thuong):
        khen_thuong.pop(star_idx)
    save_employees(employees)
    return redirect(url_for('index'))


@app.route('/add_monthly/<emp_id>', methods=['POST'])
@login_required
def add_monthly(emp_id):
    """Thêm bảng lương + ghi nhận đặc biệt hàng tháng."""
    employees = load_employees()
    emp = next((e for e in employees if e['id'] == emp_id), None)
    if not emp:
        return 'Không tìm thấy', 404

    thang = request.form.get('thang_luong', '').strip()
    luong_co_ban = emp.get('luong_co_ban', 0)
    phu_cap = parse_money(request.form.get('phu_cap', '0'))
    thuong = parse_money(request.form.get('thuong', '0'))
    khau_tru = parse_money(request.form.get('khau_tru', '0'))
    tong_luong = luong_co_ban + phu_cap + thuong - khau_tru
    ghi_nhan = request.form.get('ghi_nhan_dac_biet', '').strip()

    if thang:
        if 'luong_hang_thang' not in emp:
            emp['luong_hang_thang'] = []
        emp['luong_hang_thang'].append({
            'thang': thang,
            'luong_co_ban': luong_co_ban,
            'phu_cap': phu_cap,
            'thuong': thuong,
            'khau_tru': khau_tru,
            'tong_luong': tong_luong,
            'ghi_nhan_dac_biet': ghi_nhan,
            'ngay_them': datetime.now().strftime('%d/%m/%Y'),
        })

    save_employees(employees)
    return redirect(url_for('index'))


@app.route('/delete_monthly/<emp_id>/<int:idx>', methods=['POST'])
@login_required
def delete_monthly(emp_id, idx):
    employees = load_employees()
    emp = next((e for e in employees if e['id'] == emp_id), None)
    if not emp:
        return 'Không tìm thấy', 404
    luong_ht = emp.get('luong_hang_thang', [])
    if 0 <= idx < len(luong_ht):
        luong_ht.pop(idx)
    save_employees(employees)
    return redirect(url_for('index'))


@app.route('/update_salary/<emp_id>', methods=['POST'])
@login_required
def update_salary(emp_id):
    """Cập nhật lương cơ bản."""
    employees = load_employees()
    emp = next((e for e in employees if e['id'] == emp_id), None)
    if not emp:
        return 'Không tìm thấy', 404
    emp['luong_co_ban'] = parse_money(request.form.get('luong_co_ban', '0'))
    save_employees(employees)
    return redirect(url_for('index'))


if __name__ == '__main__':
    app.run(host='0.0.0.0', debug=True, port=5000)
