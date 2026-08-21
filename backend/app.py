import os
import math
import datetime as dt

import pandas as pd
from flask import Flask, request, jsonify, render_template, send_from_directory
from werkzeug.utils import secure_filename

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16 MB

# Ensure upload folder exists
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)

ALLOWED_EXTENSIONS = {'xlsx', 'xls'}

# The built React front-end (npm run build → ../dist). When present, Flask
# serves it at "/" and the polished console posts back to /compare below.
# When absent, Flask falls back to the classic template in templates/.
DIST_DIR = os.path.abspath(os.path.join(os.path.dirname(__file__), '..', 'dist'))


def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS


def json_safe(value):
    """Coerce pandas/numpy scalars (Timestamp, NaN, int64…) to JSON-able values."""
    if isinstance(value, (pd.Timestamp, dt.datetime, dt.date)):
        return value.isoformat()
    if isinstance(value, float) and math.isnan(value):
        return None
    try:
        if pd.isna(value):
            return None
    except (TypeError, ValueError):
        pass
    if hasattr(value, 'item'):  # numpy scalar → native python
        return value.item()
    return value


@app.after_request
def add_cors_headers(resp):
    # Lets the console call /compare from another origin (e.g. vite dev server).
    resp.headers['Access-Control-Allow-Origin'] = '*'
    resp.headers['Access-Control-Allow-Methods'] = 'GET, POST, OPTIONS'
    resp.headers['Access-Control-Allow-Headers'] = 'Content-Type'
    return resp


@app.route('/api/health')
def health():
    """Used by the front-end to auto-detect that this backend is live."""
    return jsonify({'status': 'ok', 'engine': 'pandas'})


@app.route('/')
def index():
    built = os.path.join(DIST_DIR, 'index.html')
    if os.path.exists(built):
        return send_from_directory(DIST_DIR, 'index.html')
    return render_template('index.html')


@app.route('/assets/<path:filename>')
def assets(filename):
    return send_from_directory(os.path.join(DIST_DIR, 'assets'), filename)


@app.route('/compare', methods=['POST', 'OPTIONS'])
def compare():
    if request.method == 'OPTIONS':
        return '', 204

    # Check files
    if 'baseline' not in request.files or 'comparison' not in request.files:
        return jsonify({'error': 'Both files are required'}), 400

    baseline_file = request.files['baseline']
    comparison_file = request.files['comparison']
    date_threshold = request.form.get('date_threshold', '')  # e.g., '2026-04-01'

    if baseline_file.filename == '' or comparison_file.filename == '':
        return jsonify({'error': 'No file selected'}), 400

    if not (allowed_file(baseline_file.filename) and allowed_file(comparison_file.filename)):
        return jsonify({'error': 'Invalid file type. Only .xlsx or .xls allowed'}), 400

    # Save files temporarily
    baseline_path = os.path.join(app.config['UPLOAD_FOLDER'], secure_filename(baseline_file.filename))
    comparison_path = os.path.join(app.config['UPLOAD_FOLDER'], secure_filename(comparison_file.filename))
    baseline_file.save(baseline_path)
    comparison_file.save(comparison_path)

    try:
        # Read Excel files
        df_baseline = pd.read_excel(baseline_path)
        df_comparison = pd.read_excel(comparison_path)

        # --- Configuration: adjust column names as needed ---
        id_column = 'ID'            # unique identifier column (must exist in both files)
        status_column = 'Status'    # status column in baseline
        date_column = 'Date'        # date column in baseline

        if id_column not in df_baseline.columns:
            return jsonify({'error': f"Baseline is missing the '{id_column}' column"}), 400
        if id_column not in df_comparison.columns:
            return jsonify({'error': f"Comparison is missing the '{id_column}' column"}), 400

        # Filter baseline: open items before the date threshold
        filtered = df_baseline.copy()
        if status_column in filtered.columns:
            filtered = filtered[filtered[status_column].astype(str).str.strip().str.lower() == 'open']
        if date_column in filtered.columns and date_threshold:
            filtered.loc[:, date_column] = pd.to_datetime(filtered[date_column], errors='coerce')
            threshold_date = pd.to_datetime(date_threshold)
            filtered = filtered[filtered[date_column] < threshold_date]

        # Get set of IDs present in comparison file
        comparison_ids = set(df_comparison[id_column].dropna().astype(str))

        # Find baseline records whose ID is NOT in comparison
        filtered_ids = filtered[id_column].dropna().astype(str)
        missing_ids = filtered_ids[~filtered_ids.isin(comparison_ids)].tolist()

        # Get full rows for missing IDs (to show details)
        missing_rows = filtered[filtered[id_column].astype(str).isin(missing_ids)]

        # Convert to dict for JSON (with pandas → JSON-safe values)
        result = {
            'total_baseline': len(df_baseline),
            'total_comparison': len(df_comparison),
            'total_filtered': len(filtered),
            'missing_count': len(missing_ids),
            'missing_items': [
                {k: json_safe(v) for k, v in row.items()}
                for row in missing_rows.to_dict(orient='records')
            ],
        }

        return jsonify(result)

    except Exception as e:
        return jsonify({'error': str(e)}), 500
    finally:
        # Clean up uploaded files
        if os.path.exists(baseline_path):
            os.remove(baseline_path)
        if os.path.exists(comparison_path):
            os.remove(comparison_path)


if __name__ == '__main__':
    app.run(debug=True)
