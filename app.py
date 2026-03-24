from flask import Flask, render_template, request, send_file, after_this_request, jsonify, Response, stream_with_context
import os
import time
import uuid
import threading
import json
import translator_core
from werkzeug.utils import secure_filename
from apscheduler.schedulers.background import BackgroundScheduler
import atexit

# Import configuration and validators
from config import config
from validators import DocumentValidator

app = Flask(__name__)

# Config from centralized config.py
UPLOAD_FOLDER = os.path.join(os.getcwd(), config.UPLOAD_FOLDER)
DOWNLOAD_FOLDER = os.path.join(os.getcwd(), config.DOWNLOAD_FOLDER)
ALLOWED_EXTENSIONS = config.ALLOWED_EXTENSIONS

app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['DOWNLOAD_FOLDER'] = DOWNLOAD_FOLDER
app.config['MAX_CONTENT_LENGTH'] = config.MAX_FILE_SIZE_MB * 1024 * 1024  # MB to bytes

# Ensure dirs exist
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(DOWNLOAD_FOLDER, exist_ok=True)

# === FILE CLEANUP SCHEDULER ===
def cleanup_old_files():
    """Remove files older than configured hours"""
    max_age_seconds = config.FILE_CLEANUP_HOURS * 3600
    current_time = time.time()

    for folder in [UPLOAD_FOLDER, DOWNLOAD_FOLDER]:
        try:
            for filename in os.listdir(folder):
                # Skip .gitkeep files
                if filename == '.gitkeep':
                    continue

                filepath = os.path.join(folder, filename)

                # Only process files, not directories
                if os.path.isfile(filepath):
                    file_age = current_time - os.path.getmtime(filepath)

                    if file_age > max_age_seconds:
                        os.remove(filepath)
                        print(f"[CLEANUP] Removed old file: {filename} (age: {file_age/3600:.1f}h)")

        except Exception as e:
            print(f"[CLEANUP ERROR] {folder}: {e}")

# Initialize scheduler
scheduler = BackgroundScheduler()
scheduler.add_job(func=cleanup_old_files, trigger="interval", hours=config.FILE_CLEANUP_HOURS)
scheduler.start()

# Shut down the scheduler when exiting the app
atexit.register(lambda: scheduler.shutdown())

print(f"[OK] File cleanup scheduler started (runs every {config.FILE_CLEANUP_HOURS}h)")
# === END SCHEDULER ===

# === JOB TRACKING FOR PROGRESS ===
jobs = {}  # job_id -> {status, progress, output_path, error}
jobs_lock = threading.Lock()

def update_job_status(job_id: str, status: str, progress: int = 0, output_path: str = None, error: str = None):
    """Thread-safe job status update"""
    with jobs_lock:
        if job_id in jobs:
            jobs[job_id]['status'] = status
            jobs[job_id]['progress'] = progress
            if output_path:
                jobs[job_id]['output_path'] = output_path
            if error:
                jobs[job_id]['error'] = error

def translate_worker(job_id: str, input_path: str, output_path: str, target_lang: str):
    """Background worker for translation"""
    try:
        def progress_callback(percent):
            update_job_status(job_id, 'processing', percent)

        # Perform translation
        translator_core.process_docx(input_path, output_path, target_lang, progress_callback)

        # Mark as completed
        update_job_status(job_id, 'completed', 100, output_path)
        print(f"[JOB {job_id}] Translation completed successfully")

    except Exception as e:
        error_msg = str(e)
        update_job_status(job_id, 'failed', 0, None, error_msg)
        print(f"[JOB {job_id}] Translation failed: {error_msg}")
# === END JOB TRACKING ===

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_file():
    """Handle file upload and start async translation"""
    if 'file' not in request.files:
        return jsonify({'error': 'No file part'}), 400

    file = request.files['file']
    if file.filename == '':
        return jsonify({'error': 'No selected file'}), 400

    if not file or not allowed_file(file.filename):
        return jsonify({'error': 'Invalid file type. Only .docx files are allowed'}), 400

    # Save uploaded file
    filename = secure_filename(file.filename)
    input_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    file.save(input_path)

    # Validate document
    is_valid, validation_errors = DocumentValidator.validate_docx(input_path)

    if not is_valid:
        # Cleanup invalid file
        try:
            os.remove(input_path)
        except:
            pass
        return jsonify({
            'error': 'Document validation failed',
            'details': validation_errors
        }), 400

    # Get document stats for logging
    stats = DocumentValidator.get_document_stats(input_path)
    print(f"[UPLOAD] File: {filename} | Size: {stats.get('file_size_mb', 0):.2f}MB | "
          f"Paragraphs: {stats.get('paragraphs', 0)} | Images: {stats.get('images', 0)}")

    # Prepare output filename
    base, ext = os.path.splitext(filename)
    target_lang = request.form.get('target_lang', config.TARGET_LANGUAGE)
    lang_code = target_lang[:2].upper()  # DE, FR, ES, etc.
    output_filename = f"{base}_Translated_{lang_code}{ext}"
    output_path = os.path.join(app.config['DOWNLOAD_FOLDER'], output_filename)

    # Create job
    job_id = str(uuid.uuid4())

    with jobs_lock:
        jobs[job_id] = {
            'status': 'queued',
            'progress': 0,
            'output_path': None,
            'output_filename': output_filename,
            'error': None,
            'input_path': input_path,
            'stats': stats
        }

    # Start translation in background thread
    thread = threading.Thread(
        target=translate_worker,
        args=(job_id, input_path, output_path, target_lang),
        daemon=True
    )
    thread.start()

    # Return job ID for progress tracking
    return jsonify({
        'job_id': job_id,
        'message': 'Translation started',
        'stats': stats
    }), 202  # 202 Accepted


@app.route('/progress/<job_id>')
def progress_stream(job_id):
    """Server-Sent Events endpoint for progress updates"""

    def generate():
        """Generate SSE stream"""
        if job_id not in jobs:
            yield f"data: {json.dumps({'error': 'Job not found'})}\n\n"
            return

        # Send updates until job completes or fails
        while True:
            with jobs_lock:
                if job_id not in jobs:
                    break

                job = jobs[job_id].copy()

            # Send current status
            yield f"data: {json.dumps(job)}\n\n"

            # Break if job is in terminal state
            if job['status'] in ['completed', 'failed']:
                break

            time.sleep(0.5)  # Update every 500ms

    return Response(stream_with_context(generate()), mimetype='text/event-stream')


@app.route('/download/<job_id>')
def download_result(job_id):
    """Download translated document"""
    with jobs_lock:
        if job_id not in jobs:
            return jsonify({'error': 'Job not found'}), 404

        job = jobs[job_id]

        if job['status'] != 'completed':
            return jsonify({'error': 'Translation not completed'}), 400

        output_path = job['output_path']
        output_filename = job['output_filename']

    if not output_path or not os.path.exists(output_path):
        return jsonify({'error': 'Output file not found'}), 404

    # Send file and cleanup job after response
    @after_this_request
    def cleanup_job(response):
        try:
            # Remove job from tracking
            with jobs_lock:
                if job_id in jobs:
                    del jobs[job_id]
        except Exception as e:
            print(f"Error cleaning up job {job_id}: {e}")
        return response

    return send_file(output_path, as_attachment=True, download_name=output_filename)

if __name__ == '__main__':
    print(f"Server running on http://127.0.0.1:{config.FLASK_PORT}")
    print(f"Configuration loaded from .env file")
    print(f"Target language: {config.TARGET_LANGUAGE}")
    print(f"Max file size: {config.MAX_FILE_SIZE_MB}MB")
    app.run(debug=config.FLASK_DEBUG, port=config.FLASK_PORT)
