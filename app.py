import os
import re
import shutil
import uuid

from flask import Flask, jsonify, redirect, render_template, request, send_file, session, url_for

from engine import generate_pdf
from extractor import extract_from_file
from plagiarism import scan_pdf_for_plagiarism
from reviewer import get_ai_review

app = Flask(__name__)
app.secret_key = os.getenv("FLASK_SECRET_KEY") or os.urandom(32)
app.config["MAX_CONTENT_LENGTH"] = int(os.getenv("MAX_UPLOAD_MB", "25")) * 1024 * 1024

UPLOAD_FOLDER = 'uploads'
OUTPUT_FOLDER = 'output'
ALLOWED_EXTENSIONS = {'docx', 'pdf'}
JOB_ID_PATTERN = re.compile(r'^[a-f0-9-]{36}$')

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)


def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS


def _get_current_job_id():
    job_id = session.get('job_id')
    if isinstance(job_id, str) and JOB_ID_PATTERN.match(job_id):
        return job_id
    return None


def _job_output_dir(job_id):
    return os.path.abspath(os.path.join(OUTPUT_FOLDER, job_id))


def _job_file(job_id, filename):
    return os.path.join(_job_output_dir(job_id), filename)


def _build_authors_from_form():
    names = request.form.getlist('names[]')
    depts = request.form.getlist('depts[]')
    orgs = request.form.getlist('orgs[]')
    locs = request.form.getlist('locs[]')
    emails = request.form.getlist('emails[]')

    lengths = {len(names), len(depts), len(orgs), len(locs), len(emails)}
    if len(lengths) != 1:
        raise ValueError("Author fields are inconsistent. Please resubmit the form.")

    authors = []
    for name, dept, org, loc, email in zip(names, depts, orgs, locs, emails):
        if not any([name.strip(), dept.strip(), org.strip(), loc.strip(), email.strip()]):
            continue
        authors.append({
            'name': name.strip(),
            'dept': dept.strip(),
            'org': org.strip(),
            'loc': loc.strip(),
            'email': email.strip(),
        })

    if not authors:
        raise ValueError("At least one author is required.")
    return authors


@app.route('/', methods=['GET', 'POST'])
def index():
    if request.method == 'POST':
        if 'file' not in request.files:
            return redirect(request.url)

        file = request.files['file']
        if file.filename == '' or not allowed_file(file.filename):
            return redirect(request.url)

        ext = file.filename.rsplit('.', 1)[1].lower()
        upload_mode = request.form.get('upload_mode', 'format')
        upload_id = str(uuid.uuid4())
        safe_filename = f"{upload_id}.{ext}"
        file_path = os.path.abspath(os.path.join(UPLOAD_FOLDER, safe_filename))
        file.save(file_path)

        try:
            job_id = str(uuid.uuid4())
            job_dir = _job_output_dir(job_id)
            image_dir = os.path.join(job_dir, 'images')
            os.makedirs(job_dir, exist_ok=True)
            os.makedirs(image_dir, exist_ok=True)

            if upload_mode == 'review_only':
                if ext != 'pdf':
                    raise ValueError("Review-only uploads currently require a PDF paper.")
                shutil.copyfile(file_path, _job_file(job_id, 'final_paper.pdf'))
                session['job_id'] = job_id
                session['job_mode'] = 'review_only'
                return redirect(url_for('download_success'))

            authors = _build_authors_from_form()
            data = extract_from_file(file_path, image_output_dir=image_dir)
            data['authors'] = authors

            result = generate_pdf(data, output_dir=job_dir, base_name='final_paper')
            if not result.get("success"):
                raise RuntimeError("; ".join(result.get("errors", [])) or "Failed to build final PDF.")

            session['job_id'] = job_id
            session['job_mode'] = 'format'
            return redirect(url_for('download_success'))

        except Exception as e:
            app.logger.exception("Conversion failed: %s", e)
            return redirect(request.url)
        finally:
            if os.path.exists(file_path):
                try:
                    os.remove(file_path)
                except OSError:
                    pass

    return render_template('index.html')


@app.route('/success')
def download_success():
    job_id = _get_current_job_id()
    if not job_id:
        return redirect(url_for('index'))
    return render_template(
        'download.html',
        has_docx=os.path.exists(_job_file(job_id, 'final_paper.docx')),
        job_mode=session.get('job_mode', 'format'),
    )


@app.route('/analyze', methods=['POST'])
def analyze_paper():
    job_id = _get_current_job_id()
    if not job_id:
        return jsonify({"error": "Session expired. Please regenerate the paper."}), 403

    pdf_path = _job_file(job_id, 'final_paper.pdf')
    if not os.path.exists(pdf_path):
        return jsonify({"error": "File not found. Please regenerate."}), 404

    try:
        review_data = get_ai_review(pdf_path)
        return jsonify(review_data)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route('/download/pdf')
def download_pdf():
    job_id = _get_current_job_id()
    if not job_id:
        return redirect(url_for('index'))

    path = _job_file(job_id, 'final_paper.pdf')
    if os.path.exists(path):
        return send_file(path, as_attachment=True, download_name="final_paper.pdf")
    return redirect(url_for('index'))


@app.route('/download/docx')
def download_docx_file():
    job_id = _get_current_job_id()
    if not job_id:
        return redirect(url_for('index'))

    path = _job_file(job_id, 'final_paper.docx')
    if os.path.exists(path):
        return send_file(path, as_attachment=True, download_name="final_paper.docx")
    return redirect(url_for('index'))


@app.route('/check-plagiarism', methods=['POST'])
def run_plagiarism_check():
    job_id = _get_current_job_id()
    if not job_id:
        return jsonify({"error": "Session expired. Please regenerate the paper."}), 403

    pdf_path = _job_file(job_id, 'final_paper.pdf')
    if not os.path.exists(pdf_path):
        return jsonify({"error": "No generated paper found."}), 404

    try:
        result = scan_pdf_for_plagiarism(pdf_path)
        return jsonify(result)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


if __name__ == '__main__':
    debug_mode = os.getenv("FLASK_DEBUG", "0").lower() in {"1", "true", "yes"}
    port = int(os.getenv("PORT", "5000"))
    app.run(debug=debug_mode, port=port)
