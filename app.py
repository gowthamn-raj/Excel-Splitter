
import os
import io
import pandas as pd
import zipfile
from flask import Flask, render_template, request, send_file, jsonify
from werkzeug.utils import secure_filename

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB limit

# Ensure upload directory exists
if not os.path.exists(app.config['UPLOAD_FOLDER']):
    os.makedirs(app.config['UPLOAD_FOLDER'])

def clean_filename(name):
    """Replaces illegal filename characters with underscores."""
    return "".join([c if c.isalnum() or c in (' ', '.', '_', '-') else '_' for c in str(name)])

@app.route('/')
def index():
    """Renders the main upload page."""
    return render_template('index.html')

@app.route('/upload', methods=['POST'])
def upload_file():
    """Handles initial file upload and returns sheet names."""
    if 'file' not in request.files:
        return jsonify({'error': 'No file part'}), 400
    
    file = request.files['file']
    if file.filename == '':
        return jsonify({'error': 'No selected file'}), 400

    filename = secure_filename(file.filename)
    filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    file.save(filepath)

    try:
        # Load Excel file to get sheet names
        xl = pd.ExcelFile(filepath)
        return jsonify({
            'filename': filename,
            'sheets': xl.sheet_names
        })
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/get_columns', methods=['POST'])
def get_columns():
    """Returns columns for a specific sheet in the uploaded file."""
    data = request.json
    filename = data.get('filename')
    sheet_name = data.get('sheet')
    
    filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    try:
        # Read only headers to save memory
        df = pd.read_excel(filepath, sheet_name=sheet_name, nrows=0)
        # Filter out 'Unnamed' columns
        cols = [c for c in df.columns if not str(c).startswith('Unnamed')]
        return jsonify({'columns': cols})
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/process', methods=['POST'])
def process():
    """Performs the grouping and generates the output file/zip."""
    filename = request.form.get('filename')
    sheet_name = request.form.get('sheet')
    selected_cols = request.form.getlist('columns')
    strategy = request.form.get('strategy')
    week_number = request.form.get('week_number', '')

    if not filename or not sheet_name or not selected_cols:
        return "Missing parameters", 400

    filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    df = pd.read_excel(filepath, sheet_name=sheet_name)
    base_name = os.path.splitext(filename)[0]

    # Handle 'Tabs' strategy (Single Excel File)
    if strategy == 'different_sheets':
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            grouped = df.groupby(selected_cols)
            for key, group_df in grouped:
                # Create sheet name from group key (max 31 chars)
                group_name = clean_filename("_".join(map(str, key)) if isinstance(key, tuple) else str(key))
                group_df.to_excel(writer, sheet_name=group_name[:31], index=False)
        output.seek(0)
        return send_file(output, as_attachment=True, download_name=f"{base_name}_Tabs.xlsx")

    # Handle ZIP output strategies (Folders or Single Archive)
    memory_zip = io.BytesIO()
    with zipfile.ZipFile(memory_zip, 'w', zipfile.ZIP_DEFLATED) as zf:
        grouped = df.groupby(selected_cols)
        
        for key, group_df in grouped:
            group_key_str = clean_filename("_".join(map(str, key)) if isinstance(key, tuple) else str(key))
            
            # Write group to an in-memory Excel file
            excel_buffer = io.BytesIO()
            with pd.ExcelWriter(excel_buffer, engine='openpyxl') as writer:
                group_df.to_excel(writer, index=False, sheet_name='Data')
            excel_buffer.seek(0)

            if strategy == 'single_folder':
                # Archive naming: Daily Spotchecking GSC VIM {key} WK_{n}.xlsx
                wk_suffix = f" WK_{week_number}" if week_number else ""
                out_name = f"Daily Spotchecking GSC VIM {group_key_str}{wk_suffix}.xlsx"
                zf.writestr(out_name, excel_buffer.getvalue())
            
            elif strategy == 'folders':
                # Folder naming: {key}/file.xlsx
                out_name = f"{group_key_str}/{base_name}_{group_key_str}.xlsx"
                zf.writestr(out_name, excel_buffer.getvalue())

    memory_zip.seek(0)
    return send_file(memory_zip, as_attachment=True, download_name=f"{base_name}_Processed.zip")

if __name__ == '__main__':
    app.run()