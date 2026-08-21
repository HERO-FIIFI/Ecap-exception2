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


# =====================================================================
# Risk Linker — fuzzy matching between the ECAP baseline (issues) and
# the control-testing framework (risks). Mirrors the client-side engine
# in src/lib/fuzzy.ts so both engines grade identically.
# =====================================================================

import re
import unicodedata
from html import unescape

STOPWORDS = set(
    "a an and are as at be but by due for from has have if in into is it its of on or "
    "that the their this to was were will with not no been being which who whom when "
    "where while would could should may might can such than then there these those very "
    "also per via upon over under both each any all some other more most less least own "
    "same so too just only".split()
)


def _normalize(text):
    s = str(text) if text is not None and not (isinstance(text, float) and math.isnan(text)) else ""
    s = unescape(s)                      # named entities (&amp;, &nbsp;…)
    s = re.sub(r'&#(\d+);', lambda m: ' ' if int(m.group(1)) in (10, 13, 65533) else chr(int(m.group(1))), s)
    s = unicodedata.normalize('NFD', s)
    s = ''.join(ch for ch in s if unicodedata.combining(ch) == 0)  # fold accents
    s = s.lower()
    s = re.sub(r'[^a-z0-9\s]', ' ', s)
    s = re.sub(r'\s+', ' ', s).strip()
    return s


def _tokenize(text):
    return [t for t in _normalize(text).split() if len(t) > 1 and t not in STOPWORDS]


def _bigrams(tokens):
    return {tokens[i] + ' ' + tokens[i + 1] for i in range(len(tokens) - 1)}


def _jaccard(a, b):
    sa, sb = set(a), set(b)
    if not sa or not sb:
        return 0.0
    inter = len(sa & sb)
    return inter / (len(sa) + len(sb) - inter)


def _containment(a, b):
    if not a:
        return 0.0
    sb = set(b)
    return sum(1 for t in a if t in sb) / len(a)


def _similarity(text_a, text_b):
    ta, tb = _tokenize(text_a), _tokenize(text_b)
    jac = _jaccard(ta, tb)
    cont = max(_containment(ta, tb), _containment(tb, ta))
    bg = _jaccard(list(_bigrams(ta)), list(_bigrams(tb)))
    score = min(1.0, 0.45 * jac + 0.35 * cont + 0.4 * bg)
    sb = set(tb)
    matched = sorted({t for t in ta if t in sb})
    return score, matched


def _scope_affinity(base, control):
    a, b = _tokenize(base), _tokenize(control)
    if not a or not b:
        return 0.0
    return min(1.0, _jaccard(a, b) * 1.6 + _containment(a, b) * 0.4)


def _grade(text_sim, scope_aff):
    scope_aligned = scope_aff >= 0.55
    scope_partial = scope_aff >= 0.3
    score = text_sim * 0.75 + scope_aff * 0.25
    if scope_aligned:
        score = min(1.0, score * 1.15)
    elif not scope_partial:
        score = min(score, 0.3)
    if scope_aligned and text_sim >= 0.45:
        conf = 'High'
    elif (scope_aligned and text_sim >= 0.2) or (scope_partial and text_sim >= 0.25):
        conf = 'Medium'
    elif text_sim >= 0.12:
        conf = 'Low'
    else:
        conf = 'None'
    return conf, score


def _join_cols(row, cols):
    return ' . '.join(str(row[c]) for c in cols if c in row and str(row[c]) not in ('', 'nan', 'None'))


def _rationale(conf, n_terms, scope_aff):
    if conf == 'None':
        return 'No meaningful term overlap between the exception risk and any control-testing risk description.'
    scope = ('department scope aligns' if scope_aff >= 0.55 else
             'department scope partially overlaps' if scope_aff >= 0.3 else
             'department scope differs')
    strength = {'High': 'strong shared risk terminology',
                'Medium': 'moderate shared terminology (some generic impact terms)',
                'Low': 'weak overlap driven by generic impact wording'}[conf]
    plural = '' if n_terms == 1 else 's'
    return f'{n_terms} shared risk term{plural} · {scope} · {strength}.'


@app.route('/fuzzy', methods=['POST', 'OPTIONS'])
def fuzzy():
    if request.method == 'OPTIONS':
        return '', 204

    if 'ecap' not in request.files or 'control' not in request.files:
        return jsonify({'error': 'Both the ECAP baseline and control-testing files are required'}), 400

    ecap_file = request.files['ecap']
    control_file = request.files['control']
    if ecap_file.filename == '' or control_file.filename == '':
        return jsonify({'error': 'No file selected'}), 400
    if not (allowed_file(ecap_file.filename) and allowed_file(control_file.filename)):
        return jsonify({'error': 'Invalid file type. Only .xlsx or .xls allowed'}), 400

    # --- column config posted by the console (auto-detected, overridable) ---
    form = request.form
    def cols(key, default):
        raw = form.get(key, default)
        return [c.strip() for c in raw.split(',') if c.strip()]

    status_col = form.get('status_col', 'IssueStatus')
    status_open = form.get('status_open_value', 'O').strip().lower()
    ecap_text_cols = cols('ecap_text_cols', 'IssueDesc,IssueImpact,IssueRoot')
    control_text_cols = cols('control_text_cols', 'RiskDescription,RiskDescriptionLong')
    scope_base_col = form.get('scope_base_col', 'ImpBus')
    scope_control_col = form.get('scope_control_col', 'EntityDescription')
    ecap_ref_col = form.get('ecap_ref_col', 'IssueNo')
    control_ref_col = form.get('control_ref_col', 'ControlReference')

    ecap_path = os.path.join(app.config['UPLOAD_FOLDER'], 'fuzzy_' + secure_filename(ecap_file.filename))
    control_path = os.path.join(app.config['UPLOAD_FOLDER'], 'fuzzy_' + secure_filename(control_file.filename))
    ecap_file.save(ecap_path)
    control_file.save(control_path)

    try:
        df_ecap = pd.read_excel(ecap_path)
        df_control = pd.read_excel(control_path)

        control = df_control.to_dict(orient='records')
        prepared = []
        for i, row in enumerate(control):
            ref = str(row.get(control_ref_col, '')).strip()
            prepared.append({
                'i': i,
                'label': ref or f'row {i + 1}',
                'text': _join_cols(row, control_text_cols),
                'scope': row.get(scope_control_col, ''),
            })

        open_rows = []
        for row in df_ecap.to_dict(orient='records'):
            st = str(row.get(status_col, '')).strip().lower()
            if st in ('', 'nan') or not status_open or st == status_open:
                open_rows.append(row)

        linked = []
        for idx, row in enumerate(open_rows):
            ecap_text = _join_cols(row, ecap_text_cols)
            base_scope = row.get(scope_base_col, '')
            best = None
            scored = []
            for c in prepared:
                text_sim, matched = _similarity(ecap_text, c['text'])
                aff = _scope_affinity(base_scope, c['scope'])
                conf, score = _grade(text_sim, aff)
                scored.append({'index': c['i'], 'ref': c['label'], 'score': round(score, 4), 'confidence': conf})
                cand = {
                    'ecapIndex': idx, 'controlIndex': c['i'], 'controlRef': c['label'],
                    'score': round(score, 4), 'textSim': round(text_sim, 4), 'scopeAffinity': round(aff, 4),
                    'scopeAligned': aff >= 0.55, 'confidence': conf, 'rationale': '',
                    'matchedTokens': matched, 'alternatives': [],
                }
                if best is None or cand['score'] > best['score']:
                    best = cand
            if best is None:
                linked.append({
                    'ecapIndex': idx, 'controlIndex': -1, 'controlRef': '—', 'score': 0, 'textSim': 0,
                    'scopeAffinity': 0, 'scopeAligned': False, 'confidence': 'None',
                    'rationale': 'No control-testing rows available to compare against.',
                    'matchedTokens': [], 'alternatives': [],
                })
                continue
            best['rationale'] = _rationale(best['confidence'], len(best['matchedTokens']), best['scopeAffinity'])
            best['alternatives'] = [s for s in sorted(scored, key=lambda x: -x['score']) if s['index'] != best['controlIndex']][:3]
            linked.append(best)

        count = lambda c: sum(1 for m in linked if m['confidence'] == c)
        result = {
            'total': len(df_ecap),
            'openTotal': len(open_rows),
            'linked': linked,
            'high': count('High'),
            'medium': count('Medium'),
            'low': count('Low'),
            'none': count('None'),
            'ecapHeaders': list(df_ecap.columns),
            'controlHeaders': list(df_control.columns),
            'ecapRefCol': ecap_ref_col,
            'controlRefCol': control_ref_col,
            'openRows': [{k: json_safe(v) for k, v in r.items()} for r in open_rows],
        }
        return jsonify(result)

    except Exception as e:
        return jsonify({'error': str(e)}), 500
    finally:
        if os.path.exists(ecap_path):
            os.remove(ecap_path)
        if os.path.exists(control_path):
            os.remove(control_path)


if __name__ == '__main__':
    app.run(debug=True)
