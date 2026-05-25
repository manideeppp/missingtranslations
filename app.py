from flask import Flask, request, jsonify, send_from_directory
from openpyxl import load_workbook
import tempfile
import os

app = Flask(__name__, static_folder='public')

def validate_excel(file_path):
    """Validate Excel file for missing translations"""
    try:
        workbook = load_workbook(file_path, data_only=True)
        sheet = workbook.active

        errors = []
        headers = {}

        # Read headers from first row
        for col in range(1, sheet.max_column + 1):
            header_value = sheet.cell(row=1, column=col).value

            if header_value is not None:
                language = str(header_value).strip()

                if language != "":
                    headers[col] = language

        # Validate each row
        for row in range(2, sheet.max_row + 1):
            # Check if entire row is empty
            entire_row_empty = True

            for col in headers.keys():
                value = sheet.cell(row=row, column=col).value

                if value is not None and str(value).strip() != "":
                    entire_row_empty = False
                    break

            # Skip completely empty rows
            if entire_row_empty:
                continue

            # Check for missing values in each column
            for col, language in headers.items():
                value = sheet.cell(row=row, column=col).value

                if value is None or str(value).strip() == "":
                    column_letter = sheet.cell(row=1, column=col).column_letter

                    errors.append(
                        f"Missing value → Language: '{language}', "
                        f"Cell: {column_letter}{row}"
                    )

        workbook.close()

        return {
            'success': len(errors) == 0,
            'errors': errors,
            'total_errors': len(errors)
        }

    except Exception as e:
        return {
            'success': False,
            'errors': [f'Error processing file: {str(e)}'],
            'total_errors': 1
        }


@app.route('/')
def index():
    """Serve the main page"""
    return send_from_directory('public', 'index.html')


@app.route('/api/validate', methods=['POST'])
def validate():
    """API endpoint for file validation"""
    if 'file' not in request.files:
        return jsonify({
            'success': False,
            'errors': ['No file uploaded'],
            'total_errors': 1
        }), 400

    file = request.files['file']

    if file.filename == '':
        return jsonify({
            'success': False,
            'errors': ['No file selected'],
            'total_errors': 1
        }), 400

    # Check file extension
    if not file.filename.lower().endswith(('.xlsx', '.xls')):
        return jsonify({
            'success': False,
            'errors': ['Invalid file type. Please upload an Excel file (.xlsx or .xls)'],
            'total_errors': 1
        }), 400

    # Save file temporarily
    try:
        with tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx') as tmp_file:
            file.save(tmp_file.name)
            tmp_path = tmp_file.name

        # Validate the file
        result = validate_excel(tmp_path)

        # Clean up temp file
        os.unlink(tmp_path)

        return jsonify(result)

    except Exception as e:
        return jsonify({
            'success': False,
            'errors': [f'Server error: {str(e)}'],
            'total_errors': 1
        }), 500


if __name__ == '__main__':
    print("\n" + "="*60)
    print("🚀 Translation Validator - Local Development Server")
    print("="*60)
    print("\n✓ Server starting...")
    print("✓ Open your browser to: http://localhost:5000")
    print("\nPress Ctrl+C to stop the server\n")
    app.run(debug=True, host='0.0.0.0', port=5000)
