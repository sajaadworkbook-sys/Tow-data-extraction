import os
import uuid
import tempfile
import shutil

from flask import Flask, render_template, request, send_file, flash, redirect, url_for, after_this_request
from werkzeug.utils import secure_filename

from moses_report import generate_excel

ALLOWED_EXTENSIONS = {'.txt'}
MAX_CONTENT_LENGTH = 200 * 1024 * 1024  # 200 MB

app = Flask(__name__)
app.secret_key = 'change-this-secret'  # change if deploying
app.config['MAX_CONTENT_LENGTH'] = MAX_CONTENT_LENGTH


def allowed_file(filename: str) -> bool:
    _, ext = os.path.splitext(filename.lower())
    return ext in ALLOWED_EXTENSIONS


@app.route('/', methods=['GET', 'POST'])
def index():
    if request.method == 'POST':
        f = request.files.get('report_file')
        if not f or f.filename.strip() == '':
            flash('Please upload a MOSES report .txt file.')
            return redirect(url_for('index'))

        if not allowed_file(f.filename):
            flash('Invalid file type. Please upload a .txt file.')
            return redirect(url_for('index'))

        try:
            shear_area = float(request.form.get('shear_area', '0.337'))
            pct_threshold = float(request.form.get('pct_threshold', '2.00'))
        except ValueError:
            flash('Shear Area and Threshold must be numeric.')
            return redirect(url_for('index'))

        out_name = request.form.get('out_name', 'MOSES_ALL_OUTPUTS.xlsx').strip()
        if not out_name.lower().endswith('.xlsx'):
            out_name += '.xlsx'

        tmp_dir = tempfile.mkdtemp(prefix='moses_')
        input_path = os.path.join(tmp_dir, secure_filename(f.filename))
        out_path = os.path.join(tmp_dir, f"{uuid.uuid4().hex}_{secure_filename(out_name)}")

        f.save(input_path)

        try:
            generate_excel(
                input_txt_path=input_path,
                out_xlsx_path=out_path,
                shear_area=shear_area,
                pct_threshold=pct_threshold,
            )
        except Exception as e:
            shutil.rmtree(tmp_dir, ignore_errors=True)
            flash(f'Error generating Excel: {e}')
            return redirect(url_for('index'))

        @after_this_request
        def cleanup(response):
            shutil.rmtree(tmp_dir, ignore_errors=True)
            return response

        return send_file(
            out_path,
            as_attachment=True,
            download_name=out_name,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        )

    return render_template('index.html')


if __name__ == '__main__':
    app.run(debug=True)
