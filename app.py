from flask import Flask, render_template, request, jsonify, send_file
import smtplib
import dns.resolver
from validate_email import validate_email
import openpyxl
import os
import uuid

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # Batas 16MB untuk file upload

def verify_email(email):
    # Validasi format dasar
    if not validate_email(email):
        return False, "Email format is not valid."
    
    # Dapatkan MX records untuk domain
    try:
        domain = email.split('@')[1]
        mx_records = dns.resolver.resolve(domain, 'MX')
        mx_host = str(mx_records[0].exchange).rstrip('.')
    except Exception as e:
        return False, f"Failed gets MX records: {str(e)}"
    
    # Coba koneksi SMTP untuk verifikasi mailbox
    try:
        server = smtplib.SMTP(mx_host, 25, timeout=10)
        server.helo()
        server.mail('test@example.com')  # Email pengirim dummy
        code, message = server.rcpt(email)  # Cek penerima
        server.quit()
        
        if code == 250:
            return True, "Email active."
        else:
            return False, f"Email is not active (kode SMTP: {code})."
    except Exception as e:
        return False, f"Error koneksi SMTP: {str(e)}"

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload():
    if 'file' not in request.files:
        return jsonify({'status': 'error', 'message': 'Tidak ada file yang diupload.'})
    
    file = request.files['file']
    if file.filename == '' or not file.filename.endswith('.xlsx'):
        return jsonify({'status': 'error', 'message': 'File harus berformat XLSX.'})
    
    # Simpan file dengan nama unik
    filename = str(uuid.uuid4()) + '.xlsx'
    filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    file.save(filepath)
    
    # Baca file untuk validasi dan ekstrak email
    try:
        wb = openpyxl.load_workbook(filepath)
        sheet = wb.active
        emails = []
        for row in sheet.iter_rows(min_row=2, values_only=True):  # Asumsi baris 1 adalah header
            if row[0]:  # Kolom pertama adalah email
                emails.append(row[0])
        wb.close()
    except Exception as e:
        return jsonify({'status': 'error', 'message': f'Gagal membaca file: {str(e)}'})
    
    if not emails:
        return jsonify({'status': 'error', 'message': 'File tidak mengandung kolom email.'})
    
    return jsonify({'status': 'success', 'filename': filename, 'emails': emails})

@app.route('/process', methods=['POST'])
def process():
    filename = request.form.get('filename')
    if not filename:
        return jsonify({'status': 'error', 'message': 'Filename tidak ditemukan.'})
    
    filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    if not os.path.exists(filepath):
        return jsonify({'status': 'error', 'message': 'File tidak ditemukan.'})
    
    # Baca file dan verifikasi email
    try:
        wb = openpyxl.load_workbook(filepath)
        sheet = wb.active
        results = []
        for row_idx, row in enumerate(sheet.iter_rows(min_row=2), start=2):
            email = row[0].value if row[0].value else ''
            if email:
                is_active, message = verify_email(email)
                results.append({'email': email, 'status': 'Active' if is_active else 'Not Active', 'message': message})
                # Update sheet dengan hasil
                sheet.cell(row=row_idx, column=2).value = 'Active' if is_active else 'Not Active'
                sheet.cell(row=row_idx, column=3).value = message
        
        # Simpan file hasil
        result_filename = 'result_' + filename
        result_filepath = os.path.join(app.config['UPLOAD_FOLDER'], result_filename)
        wb.save(result_filepath)
        wb.close()
    except Exception as e:
        return jsonify({'status': 'error', 'message': f'Gagal memproses: {str(e)}'})
    
    return jsonify({'status': 'success', 'results': results, 'result_filename': result_filename})

@app.route('/download/<filename>')
def download(filename):
    filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    if os.path.exists(filepath):
        return send_file(filepath, as_attachment=True, download_name='hasil_verifikasi.xlsx')
    return jsonify({'status': 'error', 'message': 'File tidak ditemukan.'})

if __name__ == '__main__':
    if not os.path.exists(app.config['UPLOAD_FOLDER']):
        os.makedirs(app.config['UPLOAD_FOLDER'])
    app.run(debug=True)