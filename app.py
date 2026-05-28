import os
import json
import tempfile
from flask import Flask, request, jsonify, send_file, render_template

app = Flask(__name__)

UPLOAD_FOLDER = os.path.join(tempfile.gettempdir(), 'result_analysis')
os.makedirs(UPLOAD_FOLDER, exist_ok=True)


_last_result = {'summary': None, 'output_path': None}


@app.route('/')
def index():
    return render_template('index.html')


@app.route('/upload', methods=['POST'])
def upload():
    if 'file' not in request.files:
        return jsonify({'error': 'No file uploaded'}), 400

    file = request.files['file']
    if not file.filename or not file.filename.lower().endswith('.csv'):
        return jsonify({'error': 'Please upload a CSV file'}), 400

    # Save uploaded CSV
    csv_path = os.path.join(UPLOAD_FOLDER, 'Details.csv')
    file.save(csv_path)

    # Output Excel path
    output_path = os.path.join(UPLOAD_FOLDER, 'RESULT_ANALYSIS_OUTPUT.xlsx')

    try:
        from generate_result_analysis import process_csv
        summary = process_csv(csv_path, output_path)
        _last_result['summary'] = summary
        _last_result['output_path'] = output_path
        return jsonify(summary)
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500


@app.route('/download')
def download():
    path = _last_result.get('output_path')
    if not path or not os.path.exists(path):
        return jsonify({'error': 'No processed file available. Upload a CSV first.'}), 404
    return send_file(path, as_attachment=True,
                     download_name='RESULT_ANALYSIS_SY_ALL_ART_OUTPUT.xlsx')


if __name__ == '__main__':
    print("Starting Result Analysis Web Server...")
    print("Open http://localhost:5000 in your browser")
    app.run(debug=True, port=5000)
