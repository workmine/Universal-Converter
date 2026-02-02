import os
import time
from flask import Flask, request, render_template, send_file, redirect, url_for
from werkzeug.utils import secure_filename
import converter

app = Flask(__name__)

# --- FIX: USE ABSOLUTE PATHS ---
# This tells Windows exactly where the folders are, stopping "File Not Found" errors.
BASE_DIR = os.path.abspath(os.path.dirname(__file__))
UPLOAD_FOLDER = os.path.join(BASE_DIR, 'uploads')
CONVERTED_FOLDER = os.path.join(BASE_DIR, 'converted')

app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['CONVERTED_FOLDER'] = CONVERTED_FOLDER

ALLOWED_EXTENSIONS = {'.png', '.jpg', '.jpeg', '.webp', '.csv', '.pdf', '.docx', '.pptx'}

# Create folders if they don't exist
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(CONVERTED_FOLDER, exist_ok=True)

def clean_up_old_files():
    current_time = time.time()
    for folder in [UPLOAD_FOLDER, CONVERTED_FOLDER]:
        if os.path.exists(folder):
            for filename in os.listdir(folder):
                file_path = os.path.join(folder, filename)
                try:
                    if os.path.isfile(file_path):
                        if (current_time - os.path.getmtime(file_path)) > 3600:
                            os.remove(file_path)
                except: pass

def is_allowed_file(filename):
    ext = os.path.splitext(filename)[1].lower()
    return ext in ALLOWED_EXTENSIONS

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['GET', 'POST'])
def upload_file():
    if request.method == 'GET':
        return redirect(url_for('index'))

    clean_up_old_files()

    if 'file' not in request.files: return 'No file part', 400
    file = request.files['file']
    if file.filename == '': return 'No selected file', 400

    if not is_allowed_file(file.filename):
        return f"Error: The file type '{os.path.splitext(file.filename)[1]}' is not supported.", 400

    target_format = request.form.get('format', 'png')
    size_mode = request.form.get('size_mode', 'none')
    password = request.form.get('password', '').strip()

    if file:
        filename = secure_filename(file.filename)
        save_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        file.save(save_path)
        
        file_ext = os.path.splitext(filename)[1].lower()
        new_filename = None
        
        # --- ROUTING LOGIC ---
        if file_ext == '.csv':
            new_filename = converter.convert_csv(save_path, app.config['CONVERTED_FOLDER'], target_format, size_mode)
        
        elif file_ext == '.pdf':
            # Check for Password Protection
            if target_format == 'protect':
                if not password:
                    return "Error: Password is required to protect the PDF.", 400
                new_filename = converter.add_password_to_pdf(save_path, app.config['CONVERTED_FOLDER'], password)
            else:
                new_filename = converter.convert_pdf(save_path, app.config['CONVERTED_FOLDER'], target_format, size_mode)
        
        elif file_ext == '.docx':
            new_filename = converter.convert_word(save_path, app.config['CONVERTED_FOLDER'], target_format, size_mode)
        
        elif file_ext == '.pptx':
            new_filename = converter.convert_pptx(save_path, app.config['CONVERTED_FOLDER'], target_format, size_mode)
        
        else:
            new_filename = converter.convert_image(save_path, app.config['CONVERTED_FOLDER'], target_format, size_mode)
        
        # --- RETURN FILE ---
        if new_filename:
            # Final check to ensure file actually exists before sending
            full_path = os.path.join(app.config['CONVERTED_FOLDER'], new_filename)
            if os.path.exists(full_path):
                return send_file(full_path, as_attachment=True)
            else:
                return "Error: File created but could not be found (Path Error).", 500
        else:
            return "Error: Internal conversion failed.", 500

if __name__ == '__main__':
    app.run(debug=True)