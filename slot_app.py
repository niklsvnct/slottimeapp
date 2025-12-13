import os
import sqlite3
from io import BytesIO
from datetime import datetime
from flask import Flask, render_template_string, redirect, url_for, request, send_from_directory, send_file
from flask_login import LoginManager, UserMixin, login_user, logout_user, login_required, current_user
from werkzeug.utils import secure_filename
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# === KONFIGURASI APLIKASI ===
app = Flask(__name__)
app.config['SECRET_KEY'] = 'kunci-rahasia-atc-sangat-aman'
app.config['UPLOAD_FOLDER'] = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'uploads')
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024 

os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

login_manager = LoginManager()
login_manager.init_app(app)
login_manager.login_view = 'login'

ALLOWED_EXTENSIONS = {'pdf', 'jpg', 'jpeg', 'png'}

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

# === HTML TEMPLATES DIPERBARUI (UI LEBIH PROFESIONAL & FORMAL) ===

LOGIN_HTML = '''
<!DOCTYPE html>
<html lang="id">
<head>
    <meta charset="UTF-8">
    <title>Login - Slot Approval</title>
    <style>
        body {
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            background: linear-gradient(rgba(0, 0, 0, 0.6), rgba(0, 0, 0, 0.6)), url("{{ url_for('static', filename='Wedabay.JPG') }}");
            background-size: cover;
            background-position: center;
            background-repeat: no-repeat;
            background-attachment: fixed;
            display: flex;
            justify-content: center;
            align-items: center;
            min-height: 100vh;
            margin: 0;
            color: #333;
        }
        .login-box {
            background: rgba(255, 255, 255, 0.97);
            padding: 40px 35px;
            border-radius: 12px;
            box-shadow: 0 10px 30px rgba(0, 0, 0, 0.25);
            width: 380px;
            text-align: center;
            max-width: 90vw;
        }
        .logo {
            margin-bottom: 20px;
        }
        .logo h2 {
            margin: 0;
            font-weight: 700;
            font-size: 24px;
            color: #0d47a1;
        }
        .logo p {
            margin: 6px 0 0;
            font-size: 14px;
            color: #546e7a;
        }
        .alert {
            padding: 10px;
            margin-bottom: 20px;
            border-radius: 6px;
            font-size: 14px;
        }
        .alert-error { background-color: #ffebee; color: #c62828; border: 1px solid #ffcdd2; }
        .alert-success { background-color: #e8f5e9; color: #2e7d32; border: 1px solid #c8e6c9; }
        input {
            width: 100%;
            padding: 12px 14px;
            margin: 10px 0 18px;
            border: 1px solid #bdbdbd;
            border-radius: 6px;
            font-size: 15px;
            box-sizing: border-box;
            transition: border-color 0.3s;
        }
        input:focus {
            outline: none;
            border-color: #1976d2;
            box-shadow: 0 0 0 2px rgba(25, 118, 210, 0.2);
        }
        button {
            width: 100%;
            padding: 12px;
            background: #0d47a1;
            color: white;
            border: none;
            border-radius: 6px;
            cursor: pointer;
            font-size: 16px;
            font-weight: 600;
            letter-spacing: 0.5px;
            transition: background 0.3s;
        }
        button:hover {
            background: #092f6b;
        }
        .register-link {
            margin-top: 20px;
            display: block;
            font-size: 14px;
            color: #1976d2;
            text-decoration: none;
            font-weight: 500;
        }
        .register-link:hover {
            text-decoration: underline;
        }
    </style>
</head>
<body>
    <div class="login-box">
        <div class="logo">
            <h2>Sistem Slot ATC</h2>
            <p>Bandara Internasional Weda Bay</p>
        </div>

        {% if error %}
        <div class="alert alert-error">{{ error }}</div>
        {% endif %}
        {% if msg %}
        <div class="alert alert-success">{{ msg }}</div>
        {% endif %}

        <form method="POST">
            <input type="text" name="username" placeholder="Username" required autocomplete="off">
            <input type="password" name="password" placeholder="Password" required>
            <button type="submit">MASUK</button>
        </form>

        <a href="{{ url_for('register') }}" class="register-link">Belum punya akun? <b>Daftar Maskapai Baru</b></a>
    </div>
</body>
</html>
'''

REGISTER_HTML = '''
<!DOCTYPE html>
<html lang="id">
<head>
    <meta charset="UTF-8">
    <title>Daftar Akun Baru</title>
    <style>
        body { font-family: 'Segoe UI', sans-serif; background: #e3f2fd; display: flex; justify-content: center; align-items: center; height: 100vh; margin: 0; }
        .box { background: white; padding: 40px; border-radius: 10px; box-shadow: 0 4px 15px rgba(0,0,0,0.1); width: 350px; text-align: center; }
        h2 { color: #0d47a1; margin-bottom: 20px; }
        input { width: 100%; padding: 12px; margin: 10px 0; border: 1px solid #ddd; border-radius: 5px; box-sizing: border-box; }
        button { width: 100%; padding: 12px; background: #0d47a1; color: white; border: none; border-radius: 5px; cursor: pointer; font-size: 16px; font-weight: bold; transition: 0.3s; }
        button:hover { background: #092f6b; }
        .login-link { margin-top: 15px; display: block; font-size: 14px; color: #555; text-decoration: none; }
    </style>
</head>
<body>
    <div class="box">
        <h2>Registrasi Maskapai</h2>
        <p style="font-size:13px; color:#666;">Silakan buat akun untuk mengajukan slot.</p>
        {% if error %}<div style="color: red; margin-bottom: 10px;">{{ error }}</div>{% endif %}
        <form method="POST">
            <input type="text" name="username" placeholder="Buat Username (Contoh: GarudaIndonesia)" required>
            <input type="text" name="password" placeholder="Buat Password" required>
            <button type="submit">DAFTAR SEKARANG</button>
        </form>
        <a href="{{ url_for('login') }}" class="login-link">Sudah punya akun? <b>Login disini</b></a>
    </div>
</body>
</html>
'''

ADMIN_DASHBOARD_HTML = '''
<!DOCTYPE html>
<html lang="id">
<head>
    <meta charset="UTF-8">
    <title>Admin Dashboard</title>
    <style>
        body { font-family: 'Segoe UI', sans-serif; background: #f5f5f5; margin: 0; padding-bottom: 50px; }
        .navbar { background: #0d47a1; color: white; padding: 16px 30px; display: flex; justify-content: space-between; align-items: center; box-shadow: 0 2px 8px rgba(0,0,0,0.15); }
        .navbar h3 { margin: 0; }
        .navbar a { color: #fff; text-decoration: none; padding: 8px 15px; border: 1px solid rgba(255,255,255,0.7); border-radius: 5px; font-size: 14px; font-weight: 500; }
        .container { padding: 30px; max-width: 1400px; margin: 20px auto; }
        .btn-download, .btn-users {
            padding: 10px 18px;
            font-weight: 600;
            border-radius: 6px;
            text-decoration: none;
            font-size: 14px;
            display: inline-flex;
            align-items: center;
            gap: 6px;
        }
        .btn-download { background: #2e7d32; color: white; }
        .btn-users { background: #546e7a; color: white; margin-right: 12px; }
        table { width: 100%; border-collapse: collapse; background: white; font-size: 13px; box-shadow: 0 2px 5px rgba(0,0,0,0.05); border-radius: 8px; overflow: hidden; margin-top: 20px; }
        th { background: #37474f; color: white; padding: 15px; text-align: left; border-bottom: 2px solid #263238; white-space: nowrap; }
        td { padding: 12px 15px; border-bottom: 1px solid #eceff1; vertical-align: middle; }
        .status-badge { padding: 5px 10px; border-radius: 15px; font-weight: bold; font-size: 11px; text-transform: uppercase; }
        .status-pending { background: #fff3e0; color: #ef6c00; }
        .status-approved { background: #e8f5e9; color: #2e7d32; }
        .status-rejected { background: #ffebee; color: #c62828; }
        .btn-view { background: #1976d2; text-decoration: none; display: inline-block; padding: 5px 10px; border-radius: 4px; color: white; font-size: 11px; margin-bottom: 5px; }
        .btn-view-green { background: #2e7d32; }
        .approval-form { background: #e0f2f1; padding: 10px; border-radius: 5px; border: 1px solid #b2dfdb; }
        .btn-approve { background: #2e7d32; color: white; border: none; padding: 5px 10px; border-radius: 3px; cursor: pointer; font-size: 11px; width: 100%; }
        .btn-reject { background: #c62828; color: white; border: none; padding: 5px 10px; border-radius: 3px; cursor: pointer; font-size: 11px; margin-top: 5px; }
        .nomor-surat { color: #1565c0; font-weight: bold; font-family: monospace; }
    </style>
</head>
<body>
    <div class="navbar">
        <h3>ADMIN DASHBOARD</h3>
        <div>Hello, {{ current_user.username }} | <a href="{{ url_for('logout') }}">Logout</a></div>
    </div>
    <div class="container">
        
        <div style="display:flex; justify-content:flex-end; align-items:center; margin-bottom:20px;">
            <a href="{{ url_for('manage_users') }}" class="btn-users">👥 Kelola Akun & Cek Password</a>
            <a href="{{ url_for('download_excel') }}" class="btn-download">📊 Download Report</a>
        </div>

        <table>
            <thead>
                <tr>
                    <th>NO. SURAT</th>
                    <th>PEMOHON</th>
                    <th>FILE ASLI</th>
                    <th>FLIGHT</th>
                    <th>RUTE</th>
                    <th>TANGGAL</th>
                    <th>STATUS</th>
                    <th width="200px">AKSI / FILE BALASAN</th>
                </tr>
            </thead>
            <tbody>
                {% for sub in submissions %}
                <tr>
                    <td class="nomor-surat">{{ sub.nomor_surat }}</td>
                    <td>{{ sub.username }}</td>
                    <td>
                        {% if sub.file_path %}
                        <a href="{{ url_for('uploaded_file', filename=sub.file_path) }}" target="_blank" class="btn-view">Lihat Asli</a>
                        {% else %} - {% endif %}
                    </td>
                    <td>{{ sub.flight_number }}</td>
                    <td>{{ sub.route }}</td>
                    <td>{{ sub.date_flight }}</td>
                    <td><span class="status-badge status-{{ sub.status }}">{{ sub.status }}</span></td>
                    <td>
                        {% if sub.status == 'pending' %}
                        <div class="approval-form">
                            <form action="{{ url_for('update_status', id=sub.id) }}" method="POST" enctype="multipart/form-data">
                                <input type="hidden" name="status" value="approved">
                                <label style="font-size:10px; font-weight:bold; color:#00695c;">Upload Surat ACC:</label><br>
                                <input type="file" name="approved_file" required style="width:180px; font-size:11px;">
                                <button type="submit" class="btn-approve">✔ Approve & Kirim</button>
                            </form>
                            <form action="{{ url_for('update_status', id=sub.id) }}" method="POST" style="margin-top:5px;">
                                <input type="hidden" name="status" value="rejected">
                                <button type="submit" class="btn-reject">✘ Reject</button>
                            </form>
                        </div>
                        {% elif sub.status == 'approved' %}
                            {% if sub.approved_file_path %}
                            <a href="{{ url_for('uploaded_file', filename=sub.approved_file_path) }}" target="_blank" class="btn-view btn-view-green">Lihat Surat Izin</a>
                            {% else %}<span style="color:green; font-size:11px;">Approved</span>{% endif %}
                        {% else %}
                            <span style="color:red; font-size:11px;">Ditolak</span>
                        {% endif %}
                    </td>
                </tr>
                {% endfor %}
            </tbody>
        </table>
    </div>
</body>
</html>
'''

ADMIN_USERS_HTML = '''
<!DOCTYPE html>
<html lang="id">
<head>
    <meta charset="UTF-8">
    <title>Manajemen User</title>
    <style>
        body { font-family: 'Segoe UI', sans-serif; background: #f5f5f5; margin: 0; }
        .navbar { background: #37474f; color: white; padding: 15px 30px; display: flex; justify-content: space-between; align-items: center; }
        .container { padding: 30px; max-width: 1000px; margin: 0 auto; }
        table { width: 100%; border-collapse: collapse; background: white; box-shadow: 0 2px 5px rgba(0,0,0,0.05); }
        th { background: #455a64; color: white; padding: 10px; text-align: left; }
        td { padding: 10px; border-bottom: 1px solid #ddd; }
        .btn-back { display:inline-block; margin-bottom:20px; text-decoration:none; color:#37474f; font-weight:bold; }
        .btn-del { background: #d32f2f; color: white; border: none; padding: 5px 10px; border-radius: 3px; cursor: pointer; }
        .password-box { background: #ffebee; color: #c62828; padding: 2px 5px; border-radius: 3px; font-family: monospace; font-weight: bold; }
    </style>
</head>
<body>
    <div class="navbar">
        <h3>MANAJEMEN USER</h3>
        <a href="{{ url_for('logout') }}" style="color:white; text-decoration:none;">Logout</a>
    </div>
    <div class="container">
        <a href="{{ url_for('admin_dashboard') }}" class="btn-back">← Kembali ke Dashboard</a>
        
        <h3>Daftar Akun & Password</h3>
        <table>
            <thead>
                <tr>
                    <th>ID</th>
                    <th>USERNAME</th>
                    <th>PASSWORD (Plain)</th>
                    <th>ROLE</th>
                    <th>AKSI</th>
                </tr>
            </thead>
            <tbody>
                {% for user in users %}
                <tr>
                    <td>{{ user.id }}</td>
                    <td><b>{{ user.username }}</b></td>
                    <td>
                        <span class="password-box">{{ user.password }}</span>
                    </td>
                    <td>{{ user.role.upper() }}</td>
                    <td>
                        {% if user.role != 'admin' %}
                        <form action="{{ url_for('delete_user', id=user.id) }}" method="POST" onsubmit="return confirm('Hapus user ini?');">
                            <button type="submit" class="btn-del">Hapus</button>
                        </form>
                        {% endif %}
                    </td>
                </tr>
                {% endfor %}
            </tbody>
        </table>
    </div>
</body>
</html>
'''

PEMOHON_FORM_HTML = '''
<!DOCTYPE html>
<html lang="id">
<head>
    <meta charset="UTF-8">
    <title>Form Pemohon</title>
    <style>
        body { font-family: 'Segoe UI', sans-serif; background: #f4f6f8; margin: 0; padding-bottom: 50px; }
        .navbar { background: #0d47a1; color: white; padding: 16px 30px; display: flex; justify-content: space-between; align-items: center; box-shadow: 0 2px 8px rgba(0,0,0,0.1); }
        .navbar h3 { margin: 0; }
        .navbar a { color: #fff; text-decoration: none; padding: 8px 15px; border: 1px solid rgba(255,255,255,0.7); border-radius: 5px; font-weight: 500; }
        .container { max-width: 1200px; margin: 30px auto; padding: 0 20px; }
        .card { background: white; padding: 25px; border-radius: 8px; box-shadow: 0 2px 10px rgba(0,0,0,0.08); margin-bottom: 25px; border-left: 5px solid #0d47a1; }
        .card-title { font-size: 18px; font-weight: bold; color: #0d47a1; margin-bottom: 15px; border-bottom: 1px solid #eee; padding-bottom: 10px; }
        label { font-weight: 500; display: block; margin-bottom: 5px; color: #555; }
        input[type="text"], input[type="date"], input[type="file"] { width: 100%; padding: 10px; border: 1px solid #cfd8dc; border-radius: 4px; margin-bottom: 10px; box-sizing: border-box; }
        .table-wrapper { overflow-x: auto; }
        table.input-table { width: 100%; min-width: 900px; border-collapse: collapse; }
        table.input-table th { background: #eceff1; padding: 10px; text-align: center; font-size: 13px; color: #455a64; border: 1px solid #cfd8dc; }
        table.input-table td { border: 1px solid #cfd8dc; padding: 0; }
        table.input-table input { border: none; margin: 0; border-radius: 0; box-shadow: none; }
        table.input-table input:focus { background: #e3f2fd; outline: none; }
        .btn { padding: 12px 20px; border: none; border-radius: 5px; cursor: pointer; font-weight: bold; color: white; font-size: 14px; }
        .btn-add { background: #546e7a; margin-top: 10px; }
        .btn-submit { background: #0d47a1; width: 100%; font-size: 16px; margin-top: 20px; }
        .btn-del { background: #ef5350; width: 30px; height: 30px; border-radius: 50%; padding: 0; line-height: 30px; text-align: center; margin: 0 auto; display: block; }
        .alert-success { background: #d4edda; color: #155724; padding: 15px; border-radius: 5px; margin-bottom: 20px; border: 1px solid #c3e6cb; }
        .history-table { width: 100%; border-collapse: collapse; margin-top: 10px; font-size: 13px; }
        .history-table th, .history-table td { border: 1px solid #ddd; padding: 10px; text-align: left; vertical-align: middle; }
        .history-table th { background: #f5f5f5; }
        .status-approved { color: green; font-weight: bold; }
        .status-rejected { color: red; font-weight: bold; }
        .status-pending { color: #ef6c00; font-weight: bold; }
        .btn-download-izin { background: #2e7d32; color: white; padding: 5px 10px; text-decoration: none; border-radius: 4px; font-size: 11px; display: inline-block; }
        .btn-download-izin:hover { background: #1b5e20; }
    </style>
    <script>
        function addRow() {
            var table = document.getElementById("slotTable").getElementsByTagName('tbody')[0];
            var newRow = table.insertRow(table.rows.length);
            var cols = 8;
            var inputs = [
                '<input type="text" name="acft_reg[]" required>',
                '<input type="text" name="acft_type[]" required>',
                '<input type="text" name="flight_number[]" required>',
                '<input type="text" name="route[]" required>',
                '<input type="text" name="std_sta[]" placeholder="e.g. 1200/1400" required>',
                '<input type="date" name="date_flight[]" required>',
                '<input type="text" name="remarks[]">',
                '<button type="button" class="btn btn-del" onclick="deleteRow(this)">x</button>'
            ];
            for(var i=0; i<cols; i++) {
                var cell = newRow.insertCell(i);
                cell.innerHTML = inputs[i];
                if(i === 7) cell.style.textAlign = "center";
            }
        }
        function deleteRow(btn) {
            var row = btn.parentNode.parentNode;
            var tbody = document.getElementById("slotTable").getElementsByTagName('tbody')[0];
            if (tbody.rows.length > 1) {
                row.parentNode.removeChild(row);
            } else {
                alert("Minimal harus ada satu baris penerbangan.");
            }
        }
    </script>
</head>
<body>
    <div class="navbar">
        <h3>Airline Slot Request Portal</h3>
        <div>Selamat datang, {{ current_user.username }} | <a href="{{ url_for('logout') }}">Logout</a></div>
    </div>
    <div class="container">
        {% if success %}<div class="alert-success"><strong>Berhasil!</strong> {{ success }}</div>{% endif %}
        <form method="POST" enctype="multipart/form-data">
            <div class="card">
                <div class="card-title">1. Lampiran File Surat Permohonan</div>
                <label>Upload Surat Asli (PDF/JPG/PNG):</label>
                <input type="file" name="surat_file" accept=".pdf,.jpg,.jpeg,.png" required>
            </div>
            <div class="card">
                <div class="card-title">2. Nomor Surat</div>
                <label>Nomor Surat (Sesuai dokumen asli):</label>
                <input type="text" name="nomor_surat" placeholder="Contoh: 001/GIA-OPS/XII/2025" required>
            </div>
            <div class="card">
                <div class="card-title">3. Isian Rincian Penerbangan</div>
                <div class="table-wrapper">
                    <table class="input-table" id="slotTable">
                        <thead>
                            <tr>
                                <th width="12%">REGISTRASI</th>
                                <th width="10%">TIPE</th>
                                <th width="10%">FLIGHT NO</th>
                                <th width="15%">RUTE</th>
                                <th width="15%">STD/STA (UTC)</th>
                                <th width="15%">TANGGAL</th>
                                <th>REMARKS</th>
                                <th width="5%"></th>
                            </tr>
                        </thead>
                        <tbody>
                            <tr>
                                <td><input type="text" name="acft_reg[]" required></td>
                                <td><input type="text" name="acft_type[]" required></td>
                                <td><input type="text" name="flight_number[]" required></td>
                                <td><input type="text" name="route[]" required></td>
                                <td><input type="text" name="std_sta[]" placeholder="e.g. 1200/1400" required></td>
                                <td><input type="date" name="date_flight[]" required></td>
                                <td><input type="text" name="remarks[]"></td>
                                <td style="text-align:center;"><button type="button" class="btn btn-del" onclick="deleteRow(this)">x</button></td>
                            </tr>
                        </tbody>
                    </table>
                </div>
                <button type="button" class="btn btn-add" onclick="addRow()">+ Tambah Baris Penerbangan</button>
            </div>
            <button type="submit" class="btn btn-submit">KIRIM PENGAJUAN</button>
        </form>
        <div class="card" style="margin-top: 40px; border-left-color: #0277bd;">
            <div class="card-title">4. Riwayat Pengajuan</div>
            {% if history %}
            <table class="history-table">
                <thead>
                    <tr>
                        <th>NO. SURAT</th>
                        <th>FILE ASLI</th>
                        <th>FLIGHT</th>
                        <th>RUTE</th>
                        <th>STATUS</th>
                        <th>DOKUMEN IZIN (ACC)</th>
                    </tr>
                </thead>
                <tbody>
                    {% for item in history %}
                    <tr>
                        <td><strong>{{ item.nomor_surat }}</strong></td>
                        <td>{% if item.file_path %}<a href="{{ url_for('uploaded_file', filename=item.file_path) }}" target="_blank">Lihat</a>{% else %}-{% endif %}</td>
                        <td>{{ item.flight_number }}</td>
                        <td>{{ item.route }}</td>
                        <td class="status-{{ item.status }}">{{ item.status.upper() }}</td>
                        <td>
                            {% if item.status == 'approved' and item.approved_file_path %}
                                <a href="{{ url_for('uploaded_file', filename=item.approved_file_path) }}" class="btn-download-izin" target="_blank">⬇ DOWNLOAD IZIN</a>
                            {% elif item.status == 'rejected' %}<span style="color:red;">-</span>
                            {% else %}<span style="color:#aaa; font-size:11px;">Menunggu Admin</span>{% endif %}
                        </td>
                    </tr>
                    {% endfor %}
                </tbody>
            </table>
            {% else %}<p style="color: #777;">Belum ada riwayat pengajuan.</p>{% endif %}
        </div>
    </div>
</body>
</html>
'''

# === LOGIKA DATABASE & USER ===
class User(UserMixin):
    def __init__(self, id, username, password, role):
        self.id = id
        self.username = username
        self.password = password
        self.role = role

def get_db():
    conn = sqlite3.connect('slot_approval.db')
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            password TEXT NOT NULL,
            role TEXT NOT NULL
        )
    ''')
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS submissions (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            nomor_surat TEXT,
            acft_reg TEXT,
            acft_type TEXT,
            flight_number TEXT,
            route TEXT,
            std_sta TEXT,
            date_flight TEXT,
            remarks TEXT,
            status TEXT DEFAULT 'pending',
            file_path TEXT,
            approved_file_path TEXT,
            created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (user_id) REFERENCES users (id)
        )
    ''')
    cursor.execute("INSERT OR IGNORE INTO users (username, password, role) VALUES (?, ?, ?)", ('admin', 'admin123', 'admin'))
    cursor.execute("INSERT OR IGNORE INTO users (username, password, role) VALUES (?, ?, ?)", ('pemohon', 'pemohon123', 'pemohon'))
    conn.commit()
    conn.close()

@login_manager.user_loader
def load_user(user_id):
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("SELECT id, username, password, role FROM users WHERE id = ?", (user_id,))
    data = cursor.fetchone()
    conn.close()
    if data:
        return User(data[0], data[1], data[2], data[3])
    return None

# === ROUTES (URL) ===

@app.route('/', methods=['GET', 'POST'])
def login():
    if current_user.is_authenticated:
        return redirect(url_for('admin_dashboard' if current_user.role == 'admin' else 'pemohon_form'))
    
    if request.method == 'POST':
        username = request.form['username']
        password = request.form['password']
        conn = get_db()
        cursor = conn.cursor()
        cursor.execute("SELECT * FROM users WHERE username = ?", (username,))
        user = cursor.fetchone()
        conn.close()
        
        if user and user['password'] == password:
            login_user(User(user['id'], user['username'], user['password'], user['role']))
            return redirect(url_for('admin_dashboard' if user['role'] == 'admin' else 'pemohon_form'))
        return render_template_string(LOGIN_HTML, error="Username atau Password Salah")
    return render_template_string(LOGIN_HTML)

@app.route('/register', methods=['GET', 'POST'])
def register():
    if current_user.is_authenticated:
        return redirect(url_for('login'))
    if request.method == 'POST':
        username = request.form['username']
        password = request.form['password']
        conn = get_db()
        cursor = conn.cursor()
        cursor.execute("SELECT id FROM users WHERE username = ?", (username,))
        existing_user = cursor.fetchone()
        if existing_user:
            conn.close()
            return render_template_string(REGISTER_HTML, error="Username sudah dipakai! Ganti yang lain.")
        
        cursor.execute("INSERT INTO users (username, password, role) VALUES (?, ?, ?)", (username, password, 'pemohon'))
        conn.commit()
        conn.close()
        return render_template_string(LOGIN_HTML, msg="Akun berhasil dibuat! Silakan Login.")
    return render_template_string(REGISTER_HTML)

@app.route('/logout')
@login_required
def logout():
    logout_user()
    return redirect(url_for('login'))

@app.route('/uploads/<filename>')
@login_required
def uploaded_file(filename):
    return send_from_directory(app.config['UPLOAD_FOLDER'], filename)

@app.route('/admin', methods=['GET', 'POST'])
@login_required
def admin_dashboard():
    if current_user.role != 'admin':
        return redirect(url_for('pemohon_form'))
    
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute('''SELECT s.*, u.username FROM submissions s JOIN users u ON s.user_id = u.id ORDER BY s.created_at DESC''')
    submissions = cursor.fetchall()
    conn.close()
    return render_template_string(ADMIN_DASHBOARD_HTML, submissions=submissions, current_user=current_user)

@app.route('/admin/users')
@login_required
def manage_users():
    if current_user.role != 'admin':
        return redirect(url_for('pemohon_form'))
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("SELECT id, username, password, role FROM users ORDER BY role, username")
    users = cursor.fetchall()
    conn.close()
    return render_template_string(ADMIN_USERS_HTML, users=users)

@app.route('/delete-user/<int:id>', methods=['POST'])
@login_required
def delete_user(id):
    if current_user.role != 'admin':
        return "Unauthorized", 403
    if id == current_user.id:
        return "Tidak bisa menghapus akun sendiri"
    conn = get_db()
    conn.execute("DELETE FROM users WHERE id = ?", (id,))
    conn.execute("DELETE FROM submissions WHERE user_id = ?", (id,))
    conn.commit()
    conn.close()
    return redirect(url_for('manage_users'))

@app.route('/pemohon', methods=['GET', 'POST'])
@login_required
def pemohon_form():
    if current_user.role != 'pemohon':
        return redirect(url_for('admin_dashboard'))
    
    msg = None
    if request.method == 'POST':
        nomor_surat = request.form.get('nomor_surat')
        file = request.files.get('surat_file')
        filename_db = None
        if file and file.filename != '' and allowed_file(file.filename):
            clean_name = secure_filename(file.filename)
            timestamp = datetime.now().strftime('%Y%m%d%H%M%S')
            filename_db = f"{timestamp}_{clean_name}"
            file.save(os.path.join(app.config['UPLOAD_FOLDER'], filename_db))
        
        acft_regs = request.form.getlist('acft_reg[]')
        acft_types = request.form.getlist('acft_type[]')
        flt_nos = request.form.getlist('flight_number[]')
        routes = request.form.getlist('route[]')
        std_stas = request.form.getlist('std_sta[]')
        dates = request.form.getlist('date_flight[]')
        remarks_list = request.form.getlist('remarks[]')
        
        conn = get_db()
        cursor = conn.cursor()
        for i in range(len(flt_nos)):
            if flt_nos[i]: 
                cursor.execute('''INSERT INTO submissions (user_id, nomor_surat, acft_reg, acft_type, flight_number, route, std_sta, date_flight, remarks, file_path) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)''', (current_user.id, nomor_surat, acft_regs[i], acft_types[i], flt_nos[i], routes[i], std_stas[i], dates[i], remarks_list[i], filename_db))
        
        conn.commit()
        conn.close()
        msg = "Pengajuan berhasil dikirim!"

    conn = get_db()
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM submissions WHERE user_id = ? ORDER BY created_at DESC", (current_user.id,))
    history = cursor.fetchall()
    conn.close()
    return render_template_string(PEMOHON_FORM_HTML, success=msg, history=history, current_user=current_user)

@app.route('/update-status/<int:id>', methods=['POST'])
@login_required
def update_status(id):
    if current_user.role != 'admin':
        return "Unauthorized", 403
    status = request.form['status']
    approved_filename = None
    if status == 'approved':
        file = request.files.get('approved_file')
        if file and file.filename != '' and allowed_file(file.filename):
            clean_name = secure_filename(file.filename)
            timestamp = datetime.now().strftime('%Y%m%d%H%M%S')
            approved_filename = f"ACC_{timestamp}_{clean_name}"
            file.save(os.path.join(app.config['UPLOAD_FOLDER'], approved_filename))
    
    conn = get_db()
    if approved_filename:
        conn.execute("UPDATE submissions SET status = ?, approved_file_path = ? WHERE id = ?", (status, approved_filename, id))
    else:
        conn.execute("UPDATE submissions SET status = ? WHERE id = ?", (status, id))
    conn.commit()
    conn.close()
    return redirect(url_for('admin_dashboard'))

@app.route('/download-excel')
@login_required
def download_excel():
    if current_user.role != 'admin':
        return "Unauthorized", 403
    conn = get_db()
    cursor = conn.cursor()
    cursor.execute('''SELECT s.nomor_surat, u.username, s.acft_reg, s.acft_type, s.flight_number, s.route, s.std_sta, s.date_flight, s.remarks, s.status, s.file_path, s.approved_file_path FROM submissions s JOIN users u ON s.user_id = u.id ORDER BY s.created_at DESC''')
    data = cursor.fetchall()
    conn.close()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Rekap Slot"
    headers = ["NO. SURAT", "PEMOHON", "REG", "TIPE", "FLIGHT NO", "RUTE", "STD/STA", "TANGGAL", "REMARKS", "STATUS", "FILE ASLI", "FILE BALASAN"]
    ws.append(headers)
    thick_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="37474F")
        cell.alignment = Alignment(horizontal="center")
        cell.border = thick_border
    for row in data:
        ws.append(list(row))
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter 
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        ws.column_dimensions[column_letter].width = (max_length + 2)
    out = BytesIO()
    wb.save(out)
    out.seek(0)
    return send_file(out, download_name="laporan_slot.xlsx", as_attachment=True)

# === MAIN PROGRAM ===
if __name__ == '__main__':
    if not os.path.exists('slot_approval.db'):
        init_db()
        print(">>> Database baru dibuat (Mode Plain Text Password).")
    app.run(debug=False)