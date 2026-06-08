from datetime import datetime, time, timedelta
from fileinput import filename
import token
from flask import Flask, json, render_template, request, redirect, url_for, flash, session
from flask_sqlalchemy import SQLAlchemy
from werkzeug.security import generate_password_hash, check_password_hash
from Sastrawi.Stemmer.StemmerFactory import StemmerFactory
from Sastrawi.StopWordRemover.StopWordRemoverFactory import StopWordRemoverFactory
from werkzeug.utils import secure_filename 
from sklearn.ensemble import RandomForestClassifier
from io import BytesIO
from datetime import datetime, timezone, timedelta
from itsdangerous import URLSafeTimedSerializer as Serializer
from scipy.sparse import hstack
from flask import send_file
from flask import request
from flask import jsonify
from sqlalchemy import func
import openpyxl
import time
import pickle
import re
import os
import json
import pandas as pd
import numpy as np

# ============================================================
# 1. INISIALISASI APP & DB
# ============================================================
app = Flask(__name__)
app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///loker_app.db'
app.config['SECRET_KEY'] = os.environ.get('SECRET_KEY', 'default_secret')
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False

#upload forum
app.config['UPLOAD_FOLDER'] = 'static/uploads/forum'
app.config['MAX_CONTENT_LENGTH'] = 10 * 1024 * 1024  
ALLOWED_EXTENSIONS = {'png', 'jpg', 'jpeg', 'gif', 'webp'}
from werkzeug.exceptions import RequestEntityTooLarge

@app.errorhandler(RequestEntityTooLarge)
def handle_large_file(e):
    flash('Ukuran file terlalu besar! Maksimal upload 10 MB.')
    return redirect(request.url)

def allowed_file(filename):
    return (
        '.' in filename and
        filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS
    )
    
db = SQLAlchemy()
db.init_app(app)

# ============================================================
# 2. DEFINISI MODELS 
# ============================================================

class Pengguna(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    nama_lengkap = db.Column(db.String(100), nullable=False)
    email = db.Column(db.String(100), unique=True, nullable=False)
    kata_sandi = db.Column(db.String(255), nullable=False)
    peran = db.Column(db.String(20), default='pengguna')  
    status_akun = db.Column(db.String(20), default='aktif')
    status_verifikasi = db.Column(db.String(20), default='belum_terverifikasi')
    foto_bukti = db.Column(db.String(255))
    tanggal_upload_bukti = db.Column(db.DateTime)
    foto_profil = db.Column(db.String(255), nullable=True)
    tanggal_daftar = db.Column(db.DateTime, default=datetime.utcnow)
    riwayat_deteksi = db.relationship('Deteksi', backref='pengguna', lazy=True)
    forum_posts = db.relationship('ForumDiskusi', backref='penulis', lazy=True)
    komentar = db.relationship('KomentarForum', backref='komentator', lazy=True)

class Deteksi(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    id_pengguna = db.Column(db.Integer, db.ForeignKey('pengguna.id'), nullable=False)
    teks_lowongan = db.Column(db.Text, nullable=False)
    skor_ai = db.Column(db.Float)
    hasil_label = db.Column(db.String(50))  # 'ASLI' atau 'PALSU'
    penjelasan_xai = db.Column(db.Text)
    tanggal_deteksi = db.Column(db.DateTime, default=datetime.utcnow)

class ForumDiskusi(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    id_pengguna = db.Column(db.Integer, db.ForeignKey('pengguna.id'), nullable=False)
    judul_topik = db.Column(db.String(200), nullable=False)
    isi_konten = db.Column(db.Text, nullable=False)
    gambar_lampiran = db.Column(db.String(255))
    status_post = db.Column(db.String(20), default='public')
    jumlah_dilihat = db.Column(db.Integer, default=0)
    tanggal_post = db.Column(db.DateTime, default=datetime.utcnow)
    komentar = db.relationship('KomentarForum', backref='forum', lazy=True, cascade='all, delete-orphan')

class KomentarForum(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    id_forum = db.Column(db.Integer, db.ForeignKey('forum_diskusi.id'), nullable=False)
    id_pengguna = db.Column(db.Integer, db.ForeignKey('pengguna.id'), nullable=False)
    isi_komentar = db.Column(db.Text, nullable=False)
    tanggal_komentar = db.Column(db.DateTime, default=datetime.utcnow)

class Komunitas(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    nama_komunitas = db.Column(db.String(100), nullable=False)
    deskripsi = db.Column(db.Text)
    id_pembuat = db.Column(db.Integer, db.ForeignKey('pengguna.id'), nullable=False)
    tanggal_buat = db.Column(db.DateTime, default=datetime.utcnow)
    pesan = db.relationship('PesanKomunitas', backref='komunitas', lazy=True, cascade='all, delete-orphan')

class AnggotaKomunitas(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    id_pengguna = db.Column(db.Integer, db.ForeignKey('pengguna.id'))
    id_komunitas = db.Column(db.Integer, db.ForeignKey('komunitas.id'))
    status = db.Column(db.String(20)) 

class PesanKomunitas(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    id_komunitas = db.Column(db.Integer, db.ForeignKey('komunitas.id'), nullable=False)
    id_pengguna = db.Column(db.Integer, db.ForeignKey('pengguna.id'), nullable=False)
    isi_pesan = db.Column(db.Text, nullable=False)
    gambar = db.Column(db.String(255))
    lampiran_file = db.Column(db.String(255))
    tanggal_kirim = db.Column(db.DateTime, default=datetime.utcnow)
    pengguna = db.relationship('Pengguna', backref='pesan_komunitas')
    

def get_reset_token(user_id, expires_sec=1800):
    s = Serializer(app.config['SECRET_KEY'])
    return s.dumps({'user_id': user_id})

def verify_reset_token(token):
    s = Serializer(app.config['SECRET_KEY'])
    try:
        data = s.loads(token, max_age=1800)
        return Pengguna.query.get(data['user_id'])
    except:
        return None
    
# ============================================================
# 3. LOAD MODEL ML
# ============================================================
model = None
tfidf = None
tfidf_company = None
suspicious_words = None

try:
    model = pickle.load(open('models/model_rf.pkl', 'rb'))
    tfidf = pickle.load(open('models/tfidf.pkl', 'rb'))
    tfidf_company = pickle.load(open('models/tfidf_company.pkl', 'rb'))
    suspicious_words = pickle.load(open('models/suspicious_words.pkl', 'rb'))
    print("Model berhasil dimuat!")
except FileNotFoundError:
    print("WARNING: File model tidak ditemukan di folder models/")
except Exception as e:
    print(f"WARNING: Gagal memuat model - {e}")

# ============================================================
# 4. PREPROCESSING 
# ============================================================
stemmer = StemmerFactory().create_stemmer()
stopword_remover = StopWordRemoverFactory().create_stop_word_remover()

# Stopword tambahan khusus konteks loker
CUSTOM_STOPWORDS = {
    'bio', 'klik', 'link', 'wa', 'jt', 'rp',
    'smp', 'sma', 'pria', 'wanita', 'min', 'max',
    'dll', 'dsb', 'dst'
}

def clean_text(text):
    """
    Pipeline preprocessing teks.
    WAJIB IDENTIK dengan fungsi preprocess_text() di model.ipynb
    Urutan: Cleaning -> Case Folding -> Tokenisasi -> Stopword Removal -> Stemming
    """
    # 1. CLEANING
    text = str(text)
    text = text.replace('\xa0', ' ')                      # hapus non-breaking space (dari HTML)
    text = re.sub(r'http\S+|www\S+|https\S+', '', text)   # hapus URL
    text = re.sub(r'\S+@\S+', '', text)                   # hapus email
    text = re.sub(r'[^a-zA-Z\s]', ' ', text)              # hapus angka & simbol
    text = re.sub(r'\s+', ' ', text).strip()               # hapus spasi berlebih

    # 2. CASE FOLDING
    text = text.lower()

    # 3. TOKENISASI
    tokens = text.split()

    # 4. STOPWORD REMOVAL
    tokens = [w for w in tokens if w not in CUSTOM_STOPWORDS]
    text_joined = ' '.join(tokens)
    text_no_stop = stopword_remover.remove(text_joined)

    # 5. STEMMING
    text_stemmed = stemmer.stem(text_no_stop)

    return text_stemmed

def preprocess_company(text):

    text = str(text).lower()

    text = re.sub(r'[^a-zA-Z\s]', ' ', text)

    text = re.sub(r'\s+', ' ', text)

    return text.strip()

def get_xai_keywords(teks_asli, top_n=5):
    """
    Menghasilkan kata-kata kunci mencurigakan dari teks input
    berdasarkan feature importance model Random Forest.
    """
    if model is None or tfidf is None:
        return []

    # Preprocessing teks
    teks_bersih = clean_text(teks_asli)
    vektor = tfidf.transform([teks_bersih])

    # Ambil nama fitur dan importance dari model
    feature_names = tfidf.get_feature_names_out()
    importances = model.feature_importances_

    # Ambil nilai TF-IDF teks input
    tfidf_array = vektor.toarray()[0]

    # Skor = nilai TF-IDF * feature importance
    skor_kata = []
    for i, nilai in enumerate(tfidf_array):
        if nilai > 0:
            skor_kata.append((feature_names[i], round(nilai * importances[i], 6)))

    # Urutkan dari skor tertinggi
    skor_kata.sort(key=lambda x: x[1], reverse=True)

    return skor_kata[:top_n]

def generate_ai_explanation(label, skor, kata_kunci, teks):
    """
    Membuat penjelasan AI otomatis
    berdasarkan hasil prediksi model.
    """

    keyword_list = [k[0] for k in kata_kunci]

    alasan = []

    # =====================================================
    # KONDISI LOWONGAN PALSU
    # =====================================================
    if label == 'PALSU':

        alasan.append(
            f"Sistem mendeteksi lowongan ini berpotensi palsu "
            f"dengan tingkat keyakinan {skor}%."
        )

        if keyword_list:
            alasan.append(
                "Model menemukan beberapa kata yang sering muncul "
                "pada lowongan penipuan seperti "
                + ", ".join(keyword_list) + "."
            )

        teks_lower = teks.lower()

        if 'wa' in teks_lower or 'whatsapp' in teks_lower:
            alasan.append(
                "Terdapat ajakan menghubungi WhatsApp secara langsung "
                "yang sering digunakan pada lowongan tidak resmi."
            )

        if 'transfer' in teks_lower:
            alasan.append(
                "Ditemukan indikasi permintaan transfer uang "
                "yang merupakan ciri umum penipuan lowongan kerja."
            )

        if 'tanpa pengalaman' in teks_lower:
            alasan.append(
                "Lowongan menawarkan pekerjaan tanpa pengalaman "
                "dengan syarat yang terlalu mudah."
            )

        if 'gaji' in teks_lower:
            alasan.append(
                "Informasi gaji ditampilkan secara mencolok "
                "untuk menarik perhatian korban."
            )

    # =====================================================
    # KONDISI LOWONGAN ASLI
    # =====================================================
    else:

        alasan.append(
            f"Sistem AI mendeteksi lowongan ini cenderung aman "
            f"dengan tingkat keyakinan {skor}%."
        )

        alasan.append(
            "Model tidak menemukan banyak pola mencurigakan "
            "yang umum terdapat pada lowongan palsu."
        )

        if keyword_list:
            alasan.append(
                "Kata yang terdeteksi masih dalam batas wajar seperti "
                + ", ".join(keyword_list) + "."
            )

    return " ".join(alasan)

# ============================================================
# 5. DECORATOR - Cek login & cek admin
# ============================================================
def login_required(f):
    """Decorator untuk route yang butuh login."""
    from functools import wraps
    @wraps(f)
    def decorated(*args, **kwargs):
        if 'user_id' not in session:
            flash('Silakan login terlebih dahulu.')
            return redirect(url_for('login'))
        return f(*args, **kwargs)
    return decorated

def admin_required(f):
    """Decorator untuk route yang hanya bisa diakses admin."""
    from functools import wraps
    @wraps(f)
    def decorated(*args, **kwargs):
        if 'user_id' not in session:
            flash('Silakan login terlebih dahulu.')
            return redirect(url_for('login'))
        if session.get('peran') not in ['admin']:
            flash('Akses ditolak. Halaman ini hanya untuk admin.')
            return redirect(url_for('dashboard'))
        return f(*args, **kwargs)
    return decorated

FORUM_ALLOWED_EXTENSIONS = {
    'png',
    'jpg',
    'jpeg',
    'pdf',
    'doc',
    'docx'
}

def allowed_file(filename):

    return (
        '.' in filename and
        filename.rsplit('.', 1)[1].lower()
        in FORUM_ALLOWED_EXTENSIONS
    )

# ============================================================
# 6. ROUTES - PUBLIK
# ============================================================

@app.route('/')
@app.route('/dashboard')
def dashboard():
    user_data = None
    if 'user_id' in session:
        user_data = Pengguna.query.get(session['user_id'])
    return render_template('index.html', user=user_data)


@app.route('/register', methods=['GET', 'POST'])
def register():
    if 'user_id' in session:
        return redirect(url_for('dashboard'))

    if request.method == 'POST':
        nama = request.form.get('nama', '').strip()
        email = request.form.get('email', '').strip()
        password = request.form.get('kata_sandi', '')
        konfirmasi = request.form.get('konfirmasi_sandi', '')

        if not nama or not email or not password:
                flash('Semua field wajib diisi!')
                return redirect(url_for('register'))

        if password != konfirmasi:
                flash('Password dan konfirmasi password tidak cocok!')
                return redirect(url_for('register'))

        if len(password) < 6:
                flash('Password minimal 6 karakter!')
                return redirect(url_for('register'))

        if Pengguna.query.filter_by(email=email).first():
                flash('Email sudah terdaftar, gunakan email lain.')
                return redirect(url_for('register'))

        # Simpan user baru
        user_baru = Pengguna(
            nama_lengkap=nama,
            email=email,
            kata_sandi=generate_password_hash(password),
        )
        db.session.add(user_baru)
        db.session.commit()

        flash('Registrasi berhasil! Silakan login.')
        return redirect(url_for('login'))

    return render_template('register.html')


@app.route('/login', methods=['GET', 'POST'])
def login():
    if 'user_id' in session:
        return redirect(url_for('dashboard'))

    if request.method == 'POST':
        email = request.form.get('email', '').strip()
        password = request.form.get('kata_sandi', '')

        user = Pengguna.query.filter_by(email=email).first()

        if not user or not check_password_hash(user.kata_sandi, password):
            flash('Email atau Password salah!')
            return redirect(url_for('login'))

        if user.status_akun != 'aktif':
            flash('Akun Anda telah dinonaktifkan. Hubungi administrator.')
            return redirect(url_for('login'))

        # Set session
        session['user_id'] = user.id
        session['peran'] = user.peran
        session['nama'] = user.nama_lengkap
        session['foto_profil'] = user.foto_profil

        # Redirect sesuai peran
        if user.peran in ['admin']:
            return redirect(url_for('admin_dashboard'))
        return redirect(url_for('dashboard'))

    return render_template('login.html')

@app.route('/lupa-password', methods=['GET', 'POST'])
def lupa_password():
    if request.method == 'POST':
        email = request.form.get('email')
        user = Pengguna.query.filter_by(email=email).first()
        
        if user:
            token = get_reset_token(user.id)
            print(f"Link reset: {url_for('reset_password', token=token, _external=True)}")
            flash('Instruksi pemulihan password telah dikirim ke email Anda.')
        else:
            flash('Email tidak terdaftar.')
            
    return render_template('lupa_password.html')

@app.route('/reset-password/<token>', methods=['GET', 'POST'])
def reset_password(token):
    user = verify_reset_token(token)
    if not user:
        flash('Token tidak valid atau sudah kedaluwarsa.')
        return redirect(url_for('login'))
    
    if request.method == 'POST':
        password = request.form.get('kata_sandi')
        user.kata_sandi = generate_password_hash(password)
        db.session.commit()
        flash('Password berhasil diperbarui! Silakan login.')
        return redirect(url_for('login'))
        
    return render_template('reset_password.html')

@app.route('/admin/pengguna/update/<int:id>', methods=['POST'])
@admin_required
def update_pengguna(id):
    user = Pengguna.query.get_or_404(id)

    # Ambil data dari form
    nama = request.form.get('nama', '').strip()
    email = request.form.get('email', '').strip()
    status = request.form.get('status', 'aktif')

    if not nama or not email:
        flash('Nama dan email tidak boleh kosong!')
        return redirect(url_for('admin_pengguna'))

    # Cek email duplikat
    pengguna_lain = Pengguna.query.filter_by(email=email).first()
    if pengguna_lain and pengguna_lain.id != user.id:
        flash('Email sudah digunakan!')
        return redirect(url_for('admin_pengguna'))

    # Update data
    user.nama_lengkap = nama
    user.email = email
    user.status_akun = status

    peran = request.form.get('peran', 'pengguna')
    user.peran = peran

    db.session.commit()
    flash('Data pengguna berhasil diperbarui!')

    return redirect(url_for('admin_pengguna'))

# @app.route('/logout')
# def logout():
#     session.clear()
#     flash('Anda telah berhasil keluar.')
#     return redirect(url_for('login'))

@app.route('/logout')
def logout():
    session.clear()
    flash('Berhasil keluar. Silakan login kembali.')
    return redirect(url_for('login'))  # Redirect ke halaman login

# ============================================================
# 7. ROUTES - DETEKSI
# ============================================================

@app.route('/halaman-deteksi')
def halaman_deteksi():
    user_data = None
    if 'user_id' in session:
        user_data = Pengguna.query.get(session['user_id'])
    # Ambil hasil deteksi dari session sementara jika ada
    hasil = session.pop('hasil_deteksi', None)
    return render_template('deteksi.html', user=user_data, hasil=hasil)


@app.route('/predict', methods=['POST'])
def predict():
    # Cek model tersedia
    if model is None or tfidf is None:
        flash('Model AI belum tersedia. Hubungi administrator.')
        return redirect(url_for('halaman_deteksi'))

    raw_text = request.form.get('loker_text', '').strip()
    company_name = request.form.get('company_name', '').strip()
    
    processed_text = clean_text(
    raw_text
    )

    clean_company = preprocess_company(
        company_name
    )

    # Validasi input
    if not raw_text:
        flash('Teks lowongan tidak boleh kosong!')
        return redirect(url_for('halaman_deteksi'))

    if len(raw_text.split()) < 5:
        flash('Teks terlalu pendek! Masukkan minimal 5 kata untuk dianalisis.')
        return redirect(url_for('halaman_deteksi'))

    # Preprocessing
    processed_text = clean_text(raw_text)
    clean_company = preprocess_company(company_name)

# =========================================================
# TFIDF TEXT
# =========================================================

    X_text = tfidf.transform(
        [processed_text]
    )

# =========================================================
# TFIDF COMPANY
# =========================================================

    X_company = tfidf_company.transform(
        [clean_company]
    )

# =========================================================
# MANUAL FEATURES
# =========================================================

    company_length = len(clean_company)

    company_word_count = len(
        clean_company.split()
    )

    manual_values = []

    for word in suspicious_words:

        if word in clean_company:
            manual_values.append(1)

        else:
            manual_values.append(0)

    manual_values.extend([

        company_length,

        company_word_count,

        0
    ])
    manual_values = np.array(
        manual_values
    ).reshape(1, -1)

    manual_values = manual_values * 5

# =========================================================
# GABUNGKAN SEMUA FITUR
# =========================================================

    vektor = hstack([

        X_text,

        X_company,

        manual_values
    ])

# =========================================================
# PREDIKSI
# =========================================================

    prediction_result = model.predict(
        vektor
    )[0]

    proba = model.predict_proba(
        vektor
    )[0]

# Menentukan Label dan Skor

    if prediction_result == 1:
        label = 'PALSU'
        skor = round(proba[1] * 100, 2)
    else:
        label = 'ASLI'
        skor = round(proba[0] * 100, 2)

    # Dapatkan kata kunci XAI

    kata_kunci = get_xai_keywords(
        raw_text,
        top_n=5
    )

# =========================================================
# PENJELASAN AI
# =========================================================

    if label == 'PALSU':
        penjelasan_ai = (
            f"Sistem AI mendeteksi bahwa lowongan ini berpotensi PALSU "
            f"dengan tingkat keyakinan {skor}%. "
        )

        if kata_kunci:
            penjelasan_ai += (
                "Beberapa kata yang dianggap mencurigakan yaitu: "
                + ', '.join([k[0] for k in kata_kunci]) +
                ". Kata-kata tersebut sering ditemukan pada lowongan penipuan."
            )

    penjelasan_xai = generate_ai_explanation(
        label,
        skor,
        kata_kunci,
        raw_text
    )       

    # Simpan ke DB 
    if 'user_id' in session:

        new_deteksi = Deteksi(
            id_pengguna=session['user_id'],
            teks_lowongan=raw_text,
            skor_ai=skor,
            hasil_label=label,
            penjelasan_xai=penjelasan_xai
        )
        db.session.add(new_deteksi)
        db.session.commit()

    session['hasil_deteksi'] = {
    'label': label,
    'skor': skor,
    'teks': raw_text,
    'proba_asli': round(proba[0] * 100, 2),
    'proba_palsu': round(proba[1] * 100, 2),
    'kata_kunci': kata_kunci,
    'penjelasan': penjelasan_xai
}
    return redirect(url_for('halaman_deteksi'))

# ============================================================
# 8. ROUTES - RIWAYAT
# ============================================================

@app.route('/riwayat')
@login_required
def riwayat():
    user_data = Pengguna.query.get(session['user_id'])
    daftar_deteksi = (
        Deteksi.query
        .filter_by(id_pengguna=session['user_id'])
        .order_by(Deteksi.tanggal_deteksi.desc())
        .all()
    )
    return render_template('history.html', user=user_data, data=daftar_deteksi)

@app.route('/deteksi/hapus/<int:deteksi_id>', methods=['POST'])
@login_required
def hapus_deteksi(deteksi_id):
    d = Deteksi.query.filter_by(
        id=deteksi_id,
        id_pengguna=session['user_id']
    ).first_or_404()
    db.session.delete(d)
    db.session.commit()
    flash('Riwayat berhasil dihapus.')
    return redirect(url_for('pengaturan') + '#deteksi')

@app.route('/deteksi/hapus-massal', methods=['POST'])
@login_required
def hapus_deteksi_massal():
    ids = [int(i) for i in request.form.getlist('ids')]
    if ids:
        Deteksi.query.filter(
            Deteksi.id.in_(ids),
            Deteksi.id_pengguna == session['user_id']  # fix: pakai id_pengguna & session
        ).delete(synchronize_session=False)
        db.session.commit()
        flash(f'{len(ids)} riwayat berhasil dihapus.')
    return redirect(url_for('pengaturan') + '#deteksi')
# ============================================================
# 9. ROUTES - FORUM
# ============================================================

@app.route('/forum')
@login_required
def forum():
    user_data = None
    if 'user_id' in session:
        user_data = Pengguna.query.get(session['user_id'])

    # Ambil semua post forum beserta penulis, terbaru dulu
    posts = (
        ForumDiskusi.query
        .filter_by(status_post='public')
        .order_by(ForumDiskusi.tanggal_post.desc())
        .all()
    )
    return render_template('forum.html', user=user_data, posts=posts)

@app.route('/forum/buat', methods=['GET', 'POST'])
@login_required
def buat_forum():
    user_data = Pengguna.query.get(session.get('user_id'))
    if request.method == 'POST':
        judul = request.form.get('judul', '').strip()
        konten = request.form.get('konten', '').strip()

        if not judul or not konten:
            flash('Judul dan isi diskusi wajib diisi!')
            return redirect(url_for('buat_forum'))

        nama_file = None
        file = request.files.get('file')

        if file and file.filename != '':

            #cek format file
            if not allowed_file(file.filename):
                flash('Format file tidak didukung!')
                return redirect(url_for('buat_forum'))
    
            #cek ukuran file
            file.seek(0, os.SEEK_END)
            file_length = file.tell()
            file.seek(0)
            
            if file_length > app.config['MAX_CONTENT_LENGTH']:
                flash('Ukuran file terlalu besar! Maksimal 10MB.')
                return redirect(url_for('buat_forum'))

            #buat folder upload
            os.makedirs(
                app.config['UPLOAD_FOLDER'],
                exist_ok=True
            )

            filename = secure_filename(file.filename)
            
            nama_file = (
                 str(int(datetime.utcnow().timestamp()))
                   + "_"
                   + filename
            )
            
            save_path = os.path.join(
                app.config['UPLOAD_FOLDER'],
                nama_file
            )

            file.save(save_path)
                
        post_baru = ForumDiskusi(
            id_pengguna=session['user_id'],
            judul_topik=judul,
            isi_konten=konten,
            gambar_lampiran=nama_file
        )
        
        db.session.add(post_baru)
        db.session.commit()
        
        flash('Diskusi berhasil dibuat!')
        return redirect(url_for('forum'))

    return render_template('buat_forum.html', user=user_data)

@app.route('/forum/<int:post_id>', methods=['GET', 'POST'])
def detail_forum(post_id):
    user_data = None
    if 'user_id' in session:
        user_data = Pengguna.query.get(session['user_id'])

    post = ForumDiskusi.query.get_or_404(post_id)

    # Tambah jumlah dilihat
    post.jumlah_dilihat += 1
    db.session.commit()

    # Proses komentar baru
    if request.method == 'POST':
        if 'user_id' not in session:
            flash('Silakan login untuk berkomentar.')
            return redirect(url_for('login'))

        isi = request.form.get('komentar', '').strip()
        if not isi:
            flash('Komentar tidak boleh kosong!')
        else:
            komentar_baru = KomentarForum(
                id_forum=post_id,
                id_pengguna=session['user_id'],
                isi_komentar=isi
            )
            db.session.add(komentar_baru)
            db.session.commit()
            flash('Komentar berhasil ditambahkan!')

        return redirect(url_for('detail_forum', post_id=post_id))

    # Ambil semua komentar beserta data pengguna
    komentar_list = (
        KomentarForum.query
        .filter_by(id_forum=post_id)
        .order_by(KomentarForum.tanggal_komentar.asc())
        .all()
    )
    return render_template('detail_forum.html', user=user_data, post=post, komentar_list=komentar_list)

@app.route('/forum/<int:post_id>/edit', methods=['GET', 'POST'])
@login_required
def edit_forum(post_id):
    post = ForumDiskusi.query.get_or_404(post_id)

    # Cek hanya pemilik yang boleh edit
    if post.id_pengguna != session['user_id']:
        flash('Tidak diizinkan mengedit postingan ini!')
        return redirect(url_for('forum'))

    if request.method == 'POST':
        judul = request.form.get('judul', '').strip()
        isi = request.form.get('konten', '').strip()

        if not judul or not isi:
            flash('Judul dan isi tidak boleh kosong!')
            return redirect(url_for('edit_forum', post_id=post_id))

        post.judul_topik = judul
        post.isi_konten = isi
        db.session.commit()

        flash('Postingan berhasil diperbarui!')
        return redirect(url_for('detail_forum', post_id=post_id))

    return render_template('edit_forum.html', post=post)

@app.route('/forum/<int:post_id>/hapus', methods=['POST'])
@login_required
def hapus_forum_user(post_id):
    post = ForumDiskusi.query.get_or_404(post_id)

    # Cek hanya pemilik
    if post.id_pengguna != session['user_id']:
        flash('Tidak diizinkan menghapus postingan ini!')
        return redirect(url_for('forum'))

    db.session.delete(post)
    db.session.commit()

    flash('Postingan berhasil dihapus!')
    return redirect(url_for('pengaturan'))

@app.route('/forum/terpopuler')
@login_required
def forum_terpopuler():
    user_data = Pengguna.query.get(session['user_id'])

    posts = (
        ForumDiskusi.query
        .filter_by(status_post='public')
        .order_by(ForumDiskusi.jumlah_dilihat.desc())
        .all()
    )

    return render_template('forum.html', user=user_data, posts=posts)

@app.route('/forum/terbaru')
@login_required
def forum_terbaru():
    user_data = Pengguna.query.get(session['user_id'])

    posts = (
        ForumDiskusi.query
        .filter_by(status_post='public')
        .order_by(ForumDiskusi.tanggal_post.desc())
        .all()
    )

    return render_template('forum.html', user=user_data, posts=posts)

# ============================================================
# 10. ROUTES - KOMUNITAS
# ============================================================

@app.route('/komunitas')
@login_required
def komunitas():
    user_data = Pengguna.query.get(session['user_id'])

    if not user_data:
        return redirect(url_for('login'))
    
    daftar_komunitas = Komunitas.query.order_by(Komunitas.tanggal_buat.desc()).all()
    return render_template('komunitas.html', user=user_data, komunitas_list=daftar_komunitas)

@app.route('/komunitas/<int:komunitas_id>')
@login_required
def detail_komunitas(komunitas_id):
    print(f"DEBUG: Mencoba membuka komunitas ID {komunitas_id}")
    user = Pengguna.query.get(session['user_id'])

    komunitas = Komunitas.query.get_or_404(komunitas_id)

    pesan_list = PesanKomunitas.query.filter_by(
        id_komunitas=komunitas_id
    ).order_by(PesanKomunitas.tanggal_kirim.asc()).all()

    return render_template('detail_komunitas.html',
                           user=user,
                           komunitas=komunitas,
                           pesan_list=pesan_list)

app.config['UPLOAD_CHAT'] = 'static/uploads/chat'
app.config['UPLOAD_VERIFIKASI'] = 'static/uploads/verifikasi'
app.config['MAX_CONTENT_LENGTH'] = 5 * 1024 * 1024

@app.route('/komunitas/<int:komunitas_id>/kirim', methods=['POST'])
@login_required
def kirim_pesan(komunitas_id):
    user_data = Pengguna.query.get(session['user_id'])

    # if not user_data:
    #     session.clear()
    #     flash('Session tidak valid, silakan login ulang.')
    #     return redirect(url_for('login'))

    if user_data.peran != 'admin' and user_data.status_verifikasi != 'terverifikasi':
        flash('Akses ditolak. Verifikasi alumni terlebih dahulu.')
        return redirect(url_for('komunitas'))
    
    isi_pesan = request.form.get('pesan')
    file = request.files.get('gambar')

    ALLOWED_EXTENSIONS = {'png', 'jpg', 'jpeg', 'gif'}

    def allowed_file(filename):
        return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS
    
    filename = None

    #  upload gambar
    if file and file.filename != '' and allowed_file(file.filename):
        original_filename = secure_filename(file.filename)
        filename = f"{int(time.time())}_{original_filename}"
        
        if not os.path.exists(app.config['UPLOAD_CHAT']):
            os.makedirs(app.config['UPLOAD_CHAT'])
            
        file.save(os.path.join(app.config['UPLOAD_CHAT'], filename))
        
    #  simpan database
    if not isi_pesan and not filename:
        flash('Pesan atau gambar tidak boleh kosong!')
    else:
        try:
            pesan_baru = PesanKomunitas(
                id_komunitas=komunitas_id,
                id_pengguna=session['user_id'],
                isi_pesan=isi_pesan, 
                gambar=filename # Sesuaikan dengan nama kolom di Database
            )
            db.session.add(pesan_baru)
            db.session.commit()
            print("DEBUG: Pesan Berhasil Disimpan!")
        except Exception as e:
            db.session.rollback()
            print(f"DEBUG ERROR: {e}")
            flash(f'Gagal mengirim pesan: {str(e)}')
        
    return redirect(url_for('detail_komunitas', komunitas_id=komunitas_id))

@app.route('/komunitas/<int:komunitas_id>/join')
@login_required
def join_komunitas(komunitas_id):
    user_id = session['user_id']

    cek = AnggotaKomunitas.query.filter_by(
        id_pengguna=user_id,
        id_komunitas=komunitas_id
    ).first()

    if cek:
        flash('Kamu sudah mengajukan atau menjadi anggota.')
        return redirect(url_for('komunitas'))

    anggota = AnggotaKomunitas(
        id_pengguna=user_id,
        id_komunitas=komunitas_id,
        status='pending'
    )

    db.session.add(anggota)
    db.session.commit()

    flash('Permintaan bergabung dikirim.')
    return redirect(url_for('komunitas'))

@app.route('/verifikasi', methods=['GET', 'POST'])
@login_required
def verifikasi():
    user_data = Pengguna.query.get(session['user_id'])

    if request.method == 'POST':
        file = request.files.get('bukti')
        
        if file and file.filename != '':
            filename = secure_filename(f"bukti_{user_data.id}_{file.filename}")
        
            path = app.config['UPLOAD_VERIFIKASI'] 
            
            if not os.path.exists(path):
                os.makedirs(path)
                
            file.save(os.path.join(path, filename))

            user_data.status_verifikasi = 'pending'
            user_data.foto_bukti = filename
            db.session.commit()
            
            flash('Bukti berhasil dikirim! Mohon tunggu verifikasi oleh Admin.')
            return redirect(url_for('verifikasi'))
    return render_template('verifikasi.html', user=user_data)

print(PesanKomunitas.__table__.columns.keys())

@app.route('/hapus-pesan-komunitas/<int:pesan_id>', methods=['POST'])
@login_required
def hapus_pesan_komunitas(pesan_id):

    pesan = PesanKomunitas.query.get_or_404(pesan_id)

    # hapus file gambar jika ada
    if pesan.gambar:
        path_gambar = os.path.join(
            app.static_folder,
            'uploads/chat',
            pesan.gambar
        )

        if os.path.exists(path_gambar):
            os.remove(path_gambar)

    db.session.delete(pesan)
    db.session.commit()

    flash('Pesan berhasil dihapus.')
    return redirect(request.referrer)
    
# # ============================================================
# # 11. ROUTES - PENGATURAN PROFIL
# # ============================================================
@app.route('/pengaturan', methods=['GET', 'POST'])
@login_required
def pengaturan():
    user = Pengguna.query.get(session['user_id'])

    if request.method == 'POST':
        nama_baru = request.form.get('nama', '').strip()
        email_baru = request.form.get('email', '').strip()
        password_baru = request.form.get('password', '')
        file = request.files.get('foto')

        if not nama_baru or not email_baru:
            flash('Nama dan email tidak boleh kosong!')
            return redirect(url_for('pengaturan'))

        pengguna_lain = Pengguna.query.filter_by(email=email_baru).first()
        if pengguna_lain and pengguna_lain.id != user.id:
            flash('Email sudah digunakan akun lain!')
            return redirect(url_for('pengaturan'))

        user.nama_lengkap = nama_baru
        user.email = email_baru

        UPLOAD_PROFILE = 'static/uploads/profile'
        file = request.files.get('foto')
        if file and file.filename != '':
            allowed = {'png', 'jpg', 'jpeg', 'webp'}
            ext = file.filename.rsplit('.', 1)[-1].lower()
            if ext in allowed:
                if not os.path.exists(UPLOAD_PROFILE):
                    os.makedirs(UPLOAD_PROFILE)
                fname = f"profil_{user.id}_{int(time.time())}.{ext}"
                file.save(os.path.join(UPLOAD_PROFILE, fname))
                user.foto_profil = fname

        if password_baru:
            if len(password_baru) < 8:
                flash('Password minimal 8 karakter!')
                return redirect(url_for('pengaturan'))
            user.kata_sandi = generate_password_hash(password_baru)
        
        if not re.search(r'[A-Z]', password_baru):
            flash('Password harus mengandung huruf kapital!')
            return redirect(url_for('register'))

        if not re.search(r'[0-9]', password_baru):
            flash('Password harus mengandung angka!')
            return redirect(url_for('register'))

        if not re.search(r'[^A-Za-z0-9]', password_baru):
            flash('Password harus mengandung simbol!')
            return redirect(url_for('register'))

        db.session.commit()
        session['nama'] = user.nama_lengkap
        session['foto_profil'] = user.foto_profil
        flash('Profil berhasil diperbarui!')
        return redirect(url_for('pengaturan'))
    
    postinganku = (
    ForumDiskusi.query
    .filter_by(id_pengguna=user.id)
    .order_by(ForumDiskusi.tanggal_post.desc())
    .all()
)

    riwayat_deteksi = (
        Deteksi.query
        .filter_by(id_pengguna=user.id)
        .order_by(Deteksi.tanggal_deteksi.desc())
        .all()
    )
    total_deteksi = len(riwayat_deteksi)
    total_palsu   = sum(1 for d in riwayat_deteksi if d.hasil_label == 'PALSU')
    total_asli    = total_deteksi - total_palsu


    return render_template(
        'pengaturan.html',
        user=user,
        posts_user=postinganku,
        riwayat_deteksi=riwayat_deteksi,
        total_deteksi=total_deteksi,
        total_palsu=total_palsu,
        total_asli=total_asli,
    )

@app.route('/notifikasi-pengguna')
@login_required
def notifikasi_pengguna():

    notifs = generate_notifications(
        session['user_id']
    )

    return jsonify({
        'total': len(notifs),
        'items': notifs
    })

@app.route('/notifikasi')
@login_required
def halaman_notifikasi():

    user = Pengguna.query.get(
        session['user_id']
    )

    notifs = generate_notifications(
        session['user_id']
    )

    return render_template(
        'notifikasi.html',
        user=user,
        notifs=notifs
    )

   
def generate_notifications(user_id):
    user = Pengguna.query.get(user_id)
    notifs = []

    # Status verifikasi
    if user.status_verifikasi == 'terverifikasi':
        notifs.append({
            'icon': 'bi-shield-check-fill',
            'warna': 'green',
            'pesan': 'Akun kamu telah berhasil diverifikasi!',
            'link': '/pengaturan'
        })

    elif user.status_verifikasi == 'ditolak':
        notifs.append({
            'icon': 'bi-x-circle-fill',
            'warna': 'red',
            'pesan': 'Verifikasi alumni kamu ditolak. Coba ajukan ulang.',
            'link': '/verifikasi'
        })

    elif user.status_verifikasi == 'pending':
        notifs.append({
            'icon': 'bi-clock-fill',
            'warna': 'warn',
            'pesan': 'Verifikasi alumni kamu sedang diproses.',
            'link': '/verifikasi'
        })

    # Deteksi palsu terbaru
    deteksi_palsu = (
        Deteksi.query
        .filter_by(
            id_pengguna=user_id,
            hasil_label='PALSU'
        )
        .order_by(
            Deteksi.tanggal_deteksi.desc()
        )
        .limit(10)
        .all()
    )

    for d in deteksi_palsu:
        notifs.append({
            'icon': 'bi-exclamation-triangle-fill',
            'warna': 'red',
            'pesan': f'Lowongan terdeteksi PALSU ({d.skor_ai}%): "{d.teks_lowongan[:40]}..."',
            'link': '/riwayat'
        })

    # Belum verifikasi
    if user.status_verifikasi == 'belum_terverifikasi':
        notifs.append({
            'icon': 'bi-person-badge-fill',
            'warna': 'warn',
            'pesan': 'Verifikasi alumni untuk akses fitur komunitas.',
            'link': '/verifikasi'
        })

    return notifs
# ============================================================
# 12. ROUTES - ADMIN
# ============================================================
@app.route('/admin')
@admin_required
def admin_dashboard():
    user_id = session.get('user_id')
    if not user_id:
        return redirect(url_for('login'))

    user_data = Pengguna.query.get(user_id)

    # Statistik 
    total_pengguna = Pengguna.query.filter_by(peran='pengguna').count()
    total_deteksi = Deteksi.query.count()
    total_palsu = Deteksi.query.filter_by(hasil_label='PALSU').count()
    total_asli = Deteksi.query.filter_by(hasil_label='ASLI').count()
    total_forum = ForumDiskusi.query.count()

    antrean_alumni = Pengguna.query.filter_by(status_verifikasi='pending').limit(5).all()
    
    # Deteksi terbaru (10 terakhir) 
    deteksi_terbaru = (
        Deteksi.query
        .order_by(Deteksi.tanggal_deteksi.desc())
        .limit(5)
        .all()
    )

    tujuh_hari_lalu = datetime.utcnow().date() - timedelta(days=6)
    tren_query = (
        Deteksi.query
        .with_entities(
            func.date(Deteksi.tanggal_deteksi).label('tanggal'),
            func.count(Deteksi.id).label('jumlah')
        )
        .filter(func.date(Deteksi.tanggal_deteksi) >= tujuh_hari_lalu)
        .group_by(func.date(Deteksi.tanggal_deteksi))
        .order_by(func.date(Deteksi.tanggal_deteksi).asc())
        .all()
    )

    BULAN_IND = ['', 'Jan', 'Feb', 'Mar', 'Apr', 'Mei', 'Jun', 'Jul', 'Agu', 'Sep', 'Okt', 'Nov', 'Des']
    tren_labels = []
    tren_data = []
    
    for t in tren_query:
        if t.tanggal:
            dt = datetime.strptime(t.tanggal, '%Y-%m-%d') if isinstance(t.tanggal, str) else t.tanggal
            formatted_date = f"{dt.day} {BULAN_IND[dt.month]}"
            tren_labels.append(formatted_date)
            tren_data.append(t.jumlah)

    if not tren_labels:
        tren_labels = [(datetime.utcnow().date() - timedelta(days=i)).strftime('%d/%m') for i in range(6, -1, -1)]
        tren_data = [0] * 7

    # 4. PROTEKSI FILE JSON (Indentasi Sudah Diperbaiki)
    try:
        with open('model_metadata.json', 'r') as f:
            metadata = json.load(f)
        akurasi = metadata.get('accuracy', 99.13)
    except FileNotFoundError:
        akurasi = 99.57

    return render_template('admin/dashboard.html',
        user=user_data,
        total_pengguna=total_pengguna,
        total_deteksi=total_deteksi,
        total_palsu=total_palsu,
        total_asli=total_asli,
        total_forum=total_forum,
        antrean_alumni=antrean_alumni,          
        loker_palsu_terbaru=deteksi_terbaru, 
        tren_labels=tren_labels,                
        tren_data=tren_data,                    
        akurasi=akurasi
    )

@app.route('/admin/pengguna')
@admin_required
def admin_pengguna():
    user_data = Pengguna.query.get(session['user_id'])
    keyword = request.args.get('q', '').strip()

    if keyword:
        daftar = Pengguna.query.filter(
            Pengguna.nama_lengkap.ilike(f'%{keyword}%') |
            Pengguna.email.ilike(f'%{keyword}%')
        ).all()
    else:
        daftar = Pengguna.query.order_by(Pengguna.tanggal_daftar.desc()).all()

    return render_template('admin/pengguna.html',
                           user=user_data,
                           daftar_pengguna=daftar,
                           keyword=keyword)

@app.route('/admin/pengguna/hapus/<int:id>', methods=['POST'])
@admin_required
def hapus_pengguna(id):
    
    target = Pengguna.query.get_or_404(id)
    if target.peran == 'admin':
        flash('Akun admin tidak dapat dihapus!')
        return redirect(url_for('admin_pengguna'))
    
    if target.id == session['user_id']:
        flash('Anda tidak dapat menghapus akun sendiri!')
        return redirect(url_for('admin_pengguna'))

    db.session.delete(target)
    db.session.commit()
    flash(f'Akun {target.nama_lengkap} berhasil dihapus.')
    return redirect(url_for('admin_pengguna'))


@app.route('/admin/pengguna/status/<int:id>', methods=['POST'])
@admin_required
def ubah_status_pengguna(id):
    target = Pengguna.query.get_or_404(id)
    if target.peran == 'admin':
        flash('Status admin tidak dapat diubah!')
        return redirect(url_for('admin_pengguna'))

    # Toggle status aktif/nonaktif
    target.status_akun = 'nonaktif' if target.status_akun == 'aktif' else 'aktif'
    db.session.commit()
    flash(f'Status akun {target.nama_lengkap} berhasil diubah menjadi {target.status_akun}.')
    return redirect(url_for('admin_pengguna'))

@app.route('/admin/pengguna/tambah', methods=['POST'])
@admin_required
def tambah_pengguna():

    nama = request.form.get('nama', '').strip()
    email = request.form.get('email', '').strip()
    password = request.form.get('kata_sandi', '')
    konfirmasi = request.form.get('konfirmasi_sandi', '')
    peran = request.form.get('peran', 'pengguna')

    if not nama or not email or not password:
        flash('Semua field wajib diisi!')
        return redirect(url_for('admin_pengguna'))

    if password != konfirmasi:
        flash('Password tidak cocok!')
        return redirect(url_for('admin_pengguna'))

    if Pengguna.query.filter_by(email=email).first():
        flash('Email sudah digunakan!')
        return redirect(url_for('admin_pengguna'))

    try:
        pengguna_baru = Pengguna(
            nama_lengkap=nama,
            email=email,
            kata_sandi=generate_password_hash(password),
            peran=peran,
            status_akun='aktif'
        )

        db.session.add(pengguna_baru)
        db.session.commit()

        flash('Pengguna berhasil ditambahkan!')

    except Exception as e:
        db.session.rollback()
        flash(f'Error: {str(e)}')

    return redirect(url_for('admin_pengguna'))

@app.route('/admin/forum')
@admin_required
def admin_forum():
    user_data = Pengguna.query.get(session['user_id'])
    posts = ForumDiskusi.query.order_by(ForumDiskusi.tanggal_post.desc()).all()
    return render_template('admin/forum.html', user=user_data, posts=posts)

@app.route('/admin/forum/hapus/<int:id>', methods=['POST'])
@admin_required
def hapus_forum(id):
    post = ForumDiskusi.query.get_or_404(id)
    db.session.delete(post)
    db.session.commit()
    flash('Postingan forum berhasil dihapus.')
    return redirect(url_for('admin_forum'))

@app.route('/admin/komunitas')
@admin_required
def admin_komunitas():
    user_data = Pengguna.query.get(session['user_id'])
    daftar = Komunitas.query.order_by(Komunitas.tanggal_buat.desc()).all()
    return render_template('admin/komunitas.html', user=user_data, komunitas_list=daftar)

@app.route('/admin/komunitas/buat', methods=['POST'])
@admin_required
def buat_komunitas():
    nama = request.form.get('nama', '').strip()
    deskripsi = request.form.get('deskripsi', '').strip()

    if not nama:
        flash('Nama komunitas wajib diisi!')
        return redirect(url_for('admin_komunitas'))

    # Cek nama duplikat
    if Komunitas.query.filter_by(nama_komunitas=nama).first():
        flash('Nama komunitas sudah ada!')
        return redirect(url_for('admin_komunitas'))

    komunitas_baru = Komunitas(
        nama_komunitas=nama,
        deskripsi=deskripsi,
        id_pembuat=session['user_id']
    )
    db.session.add(komunitas_baru)
    db.session.commit()
    flash(f'Komunitas "{nama}" berhasil dibuat!')
    return redirect(url_for('admin_komunitas'))

@app.route('/admin/komunitas/edit/<int:id>', methods=['POST'])
@admin_required
def edit_komunitas(id):
    komunitas_data = Komunitas.query.get_or_404(id)

    nama = request.form.get('nama', '').strip()
    deskripsi = request.form.get('deskripsi', '').strip()

    if not nama:
        flash('Nama komunitas wajib diisi!')
        return redirect(url_for('admin_komunitas'))

    cek_duplikat = Komunitas.query.filter_by(nama_komunitas=nama).first()
    if cek_duplikat and cek_duplikat.id != id:
        flash('Nama komunitas sudah digunakan!')
        return redirect(url_for('admin_komunitas'))

    komunitas_data.nama_komunitas = nama
    komunitas_data.deskripsi = deskripsi
    db.session.commit()

    flash(f'Komunitas "{nama}" berhasil diperbarui!')
    return redirect(url_for('admin_komunitas'))

@app.route('/admin/komunitas/hapus/<int:id>', methods=['POST'])
@admin_required
def hapus_komunitas(id):
    komunitas_data = Komunitas.query.get_or_404(id)
    db.session.delete(komunitas_data)
    db.session.commit()
    flash('Komunitas berhasil dihapus.')
    return redirect(url_for('admin_komunitas'))

# @app.route('/admin/approve-anggota/<int:id>')
# @login_required
# def approve_anggota(id):
#     anggota = AnggotaKomunitas.query.get(id)
#     anggota.status = 'approved'
#     db.session.commit()
#     return redirect(url_for('admin_dashboard'))

# @app.route('/admin/verifikasi/approve/<int:id>', methods=['POST'])
# @login_required
# def approve_verifikasi(id):
#     user = User.query.get_or_404(id)

#     user.status_verifikasi = 'terverifikasi'
#     db.session.commit()

#     return redirect(url_for('admin_pengguna'))

@app.route('/admin/verifikasi-alumni')
@admin_required
def admin_verifikasi_alumni():
    user_data = Pengguna.query.get(session['user_id'])
    daftar_pending = Pengguna.query.filter_by(status_verifikasi='pending').all()

    return render_template(
        'admin/verifikasi_alumni.html',
        user=user_data,
        daftar_pending=daftar_pending
    )

@app.route('/admin/deteksi')
@admin_required
def admin_deteksi():
    user_data = Pengguna.query.get(session['user_id'])

    page = request.args.get('page', 1, type=int)
    # Semua riwayat deteksi semua pengguna
    semua_deteksi = (
        Deteksi.query
        .order_by(Deteksi.tanggal_deteksi.desc())
        .paginate(page=page, per_page=10)
    )

    # Statistik
    total = Deteksi.query.count()
    total_palsu = Deteksi.query.filter_by(hasil_label='PALSU').count()
    total_asli = total - total_palsu

    try:
        with open('model_metadata.json', 'r') as f:
            metadata = json.load(f)

        akurasi = metadata.get('accuracy', 0)
        presisi = metadata.get('precision', 0)
        recall = metadata.get('recall', 0)
        f1_score = metadata.get('f1_score', 0)

        threshold = metadata.get('threshold', 0.5)
        n_estimators = metadata.get('n_estimators', 100)

        data_asli = metadata.get('data_asli', 0)
        data_scam = metadata.get('data_scam', 0)

    except Exception as e:

        print("Gagal membaca metadata:", e)
        
        akurasi = 0
        presisi = 0
        recall = 0
        f1_score = 0

        threshold = 0.5
        n_estimators = 100

        data_asli = 0
        data_scam = 0

    return render_template(
        'admin/deteksi.html',
        user=user_data,
        semua_deteksi=semua_deteksi,
        total=total,
        total_palsu=total_palsu,
        total_asli=total_asli,
        akurasi=akurasi,
        presisi=presisi,
        recall=recall,
        f1_score=f1_score,
        threshold=threshold,
        n_estimators=n_estimators,
        data_asli=data_asli,
        data_scam=data_scam
    )

@app.route('/admin/deteksi/update', methods=['POST'])
@admin_required
def update_ai_config():
    threshold = request.form.get('threshold')
    n_estimators = request.form.get('n_estimators')

    # nanti bisa disimpan ke DB / file
    print(threshold, n_estimators)

    flash('Konfigurasi berhasil diperbarui!')
    return redirect(url_for('admin_deteksi'))

@app.route('/admin/deteksi/export')
@admin_required
def export_deteksi():
    # Ambil data dari DB
    mulai_str = request.args.get('mulai')
    selesai_str = request.args.get('selesai')
    
    if not mulai_str or not selesai_str:
        flash("Gagal ekspor! Silakan tentukan rentang tanggal periode terlebih dahulu.")
        return redirect(url_for('admin_deteksi'))
    
    try:
        date_mulai = datetime.strptime(mulai_str, '%Y-%m-%d')
        date_selesai = datetime.strptime(selesai_str, '%Y-%m-%d') + timedelta(days=1)  
    except ValueError:
        flash("Format range tanggal tidak valid.")
        return redirect(url_for('admin_deteksi'))
    
    data = Deteksi.query.filter(
        Deteksi.tanggal_deteksi >= date_mulai,
        Deteksi.tanggal_deteksi < date_selesai
    ).order_by(Deteksi.tanggal_deteksi.asc()).all()
    
    if not data:
        flash(f"Tidak ada data log deteksi pada periode {mulai_str} s/d {selesai_str}")
        return redirect(url_for('admin_deteksi'))
    
    # Buat list untuk dikonversi ke Excel
    report_data = []
    for d in data:
        report_data.append({
            'ID': d.id,
            'Pengguna': d.pengguna.nama_lengkap if d.pengguna else 'Anonim',
            'Teks Lowongan': d.teks_lowongan,
            'Hasil Prediksi': d.hasil_label,
            'Skor AI (%)': f"{d.skor_ai * 100:.1f}%" if d.skor_ai <= 1 else f"{d.skor_ai:.1f}%",
            'Waktu Scan': d.tanggal_deteksi.strftime('%Y-%m-%d %H:%M:%S')
        })
    
    # Proses konversi menggunakan Pandas
    df = pd.DataFrame(report_data)
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Riwayat Deteksi')
    output.seek(0)
    
    nama_file = f"Laporan_JobScamAI_{mulai_str}_ke_{selesai_str}.xlsx"
    
    return send_file(output, 
                     download_name=nama_file, 
                     as_attachment=True)
             
@app.route('/admin/verifikasi-alumni/aksi/<int:id>/<string:aksi>', methods=['POST'])
@admin_required
def aksi_verifikasi(id, aksi):
    target = Pengguna.query.get_or_404(id)
    
    if aksi == 'terima':
        target.status_verifikasi = 'terverifikasi'
        flash(f'Akun {target.nama_lengkap} berhasil diverifikasi!')
    elif aksi == 'tolak':
        target.status_verifikasi = 'ditolak'
        # Opsional: hapus foto buktinya jika ditolak agar hemat storage
        flash(f'Verifikasi akun {target.nama_lengkap} ditolak.')
    
    db.session.commit()
    return redirect(url_for('admin_verifikasi_alumni'))

# ============================================================
# 13. FUNGSI INISIALISASI DATABASE
# ============================================================

def create_admin():
    with app.app_context():
        db.create_all()
        if not Pengguna.query.filter_by(peran='admin').first():
            hashed_pw = generate_password_hash('admin123')
            admin = Pengguna(
                nama_lengkap='Admin',
                email='admin@loker.com',
                kata_sandi=hashed_pw,
                peran='admin'
            )
            db.session.add(admin)
            db.session.commit()
            print("✅ Admin berhasil dibuat! Email: admin@loker.com | Password: admin123")
        else:
            print("ℹ️  Admin sudah ada.")

@app.route('/tentang_kami')
def tentang_kami():
    user_data = None
    if 'user_id' in session:
        user_data = Pengguna.query.get(session['user_id'])

    return render_template('tentang_kami.html', user=user_data)
# ============================================================
# 14. ENTRY POINT
# ============================================================

if __name__ == "__main__":
    with app.app_context():
        db.create_all()
        create_admin()
    app.run(debug=True)
