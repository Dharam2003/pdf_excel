# IMPORTANT: Eventlet monkey patching must happen before any other imports
import eventlet
eventlet.monkey_patch()

from flask import Flask, render_template_string, request, send_file, jsonify
from flask_socketio import SocketIO
import fitz  # PyMuPDF
import openpyxl
from openpyxl.styles import Font, Alignment
import io
import base64
import json
import requests
import re
import os

app = Flask(__name__)
# It's better to keep the key in an environment variable in production
app.config['SECRET_KEY'] = os.environ.get('SECRET_KEY', 'your-very-secret-key')
socketio = SocketIO(app, async_mode='eventlet')

# --- Configuration ---
# The API key is now read from an environment variable for security.
# On Render, you set this in the 'Environment' section for your service.
API_KEY = os.environ.get("API_KEY")

UPLOAD_FOLDER = 'uploads'
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER

# --- Helper Functions from previous script ---

def sanitize_text(text):
    """Removes illegal characters from a string so it can be written to Excel."""
    if isinstance(text, str):
        return re.sub(r'[^\w\s.,()/-]', '', text)
    return text

def extract_table_with_api(doc, page_num, total_pages):
    """Extracts table data from a specific page using the Gemini API and emits progress."""
    if not API_KEY:
        socketio.emit('progress', {'status': 'Error: API Key is not configured on the server.', 'percentage': 100})
        return None

    socketio.emit('progress', {
        'status': f'Processing Page {page_num + 1} of {total_pages}: Converting to image...',
        'percentage': int(((page_num + 0.25) / total_pages) * 100)
    })
    
    try:
        page = doc.load_page(page_num)
        pix = page.get_pixmap(dpi=200) # Lower DPI for faster processing in web app
        img_data = pix.tobytes("png")
        base64_image_data = base64.b64encode(img_data).decode('utf-8')
    except Exception as e:
        socketio.emit('progress', {'status': f'Error on page {page_num + 1}: {e}', 'percentage': 100})
        return None

    socketio.emit('progress', {
        'status': f'Processing Page {page_num + 1} of {total_pages}: Sending to AI for analysis...',
        'percentage': int(((page_num + 0.5) / total_pages) * 100)
    })

    api_url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash-preview-05-20:generateContent?key={API_KEY}"
    prompt = """
    Analyze the provided image of a financial document. 
    Extract all the rows from any tables present. If there are no tables, return an empty list.
    Return the data as a JSON object with a single key "table_data", 
    which contains a list of lists. Each inner list should represent a row.
    """
    json_schema = { "type": "OBJECT", "properties": { "table_data": { "type": "ARRAY", "items": { "type": "ARRAY", "items": { "type": "STRING" } } } } }
    payload = { "contents": [ { "parts": [ {"text": prompt}, { "inline_data": { "mime_type": "image/png", "data": base64_image_data } } ] } ], "generationConfig": { "response_mime_type": "application/json", "responseSchema": json_schema } }

    try:
        response = requests.post(api_url, json=payload, timeout=120)
        response.raise_for_status()
        result = response.json()
        content = result.get('candidates', [{}])[0].get('content', {}).get('parts', [{}])[0].get('text')
        
        if not content:
            socketio.emit('progress', {'status': f'Page {page_num + 1}: No content returned from API.'})
            return None
        
        extracted_json = json.loads(content)
        table_data = extracted_json.get("table_data")

        if table_data:
            socketio.emit('progress', {
                'status': f'Page {page_num + 1} of {total_pages}: Successfully extracted {len(table_data)} rows.',
                'percentage': int(((page_num + 1) / total_pages) * 100)
            })
            return table_data
        else:
            socketio.emit('progress', {'status': f'Page {page_num + 1}: No table data found.'})
            return None
    except Exception as e:
        socketio.emit('progress', {'status': f'API Error on page {page_num + 1}: {e}', 'percentage': 100})
        return None

def create_excel_file(data):
    """Creates a transposed Excel file in memory."""
    if not data:
        return None

    max_cols = max(len(row) for row in data) if data else 0
    padded_data = [row + [''] * (max_cols - len(row)) for row in data]
    transposed_data = list(map(list, zip(*padded_data)))

    if not transposed_data:
        return None

    headers = [sanitize_text(header) for header in transposed_data[0]]
    final_data_rows = transposed_data[1:]

    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = 'Financial Results'
    sheet.append(headers)
    for cell in sheet[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal='center')

    for row_data in final_data_rows:
        sanitized_row = [sanitize_text(cell) for cell in row_data]
        sheet.append(sanitized_row)

    for col in sheet.columns:
        max_length = 0
        column = col[0].column_letter
        for cell in col:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        adjusted_width = (max_length + 2)
        sheet.column_dimensions[column].width = adjusted_width

    # Save to a memory buffer
    mem_file = io.BytesIO()
    workbook.save(mem_file)
    mem_file.seek(0)
    return mem_file

# --- Background Task for Processing ---
def process_pdf_task(filepath):
    """The main background task that processes the PDF and emits progress."""
    try:
        doc = fitz.open(filepath)
        num_pages = len(doc)
        socketio.emit('progress', {'status': f'Found {num_pages} page(s). Starting processing...'})
        
        all_pages_data = []
        for page_num in range(num_pages):
            table_data = extract_table_with_api(doc, page_num, num_pages)
            if table_data:
                all_pages_data.extend(table_data)
            eventlet.sleep(0.1) # Yield control to allow other requests to be handled

        doc.close()

        if not all_pages_data:
            socketio.emit('progress', {'status': 'Processing complete, but no data was extracted.', 'percentage': 100})
            socketio.emit('processing_complete', {'error': 'No data could be extracted from the PDF.'})
            return

        socketio.emit('progress', {'status': 'Creating Excel file...', 'percentage': 100})
        excel_buffer = create_excel_file(all_pages_data)
        
        if excel_buffer:
            output_filename = "extracted_data.xlsx"
            final_filepath = os.path.join(app.config['UPLOAD_FOLDER'], output_filename)
            with open(final_filepath, 'wb') as f:
                f.write(excel_buffer.getvalue())
            
            socketio.emit('progress', {'status': 'Done!', 'percentage': 100})
            socketio.emit('processing_complete', {'download_url': f'/download/{output_filename}'})
        else:
            socketio.emit('processing_complete', {'error': 'Failed to create the Excel file.'})

    except Exception as e:
        socketio.emit('progress', {'status': f'A critical error occurred: {e}', 'percentage': 100})
        socketio.emit('processing_complete', {'error': str(e)})
    finally:
        # Clean up the uploaded file
        if os.path.exists(filepath):
            os.remove(filepath)


# --- Flask Routes ---
@app.route('/')
def index():
    return render_template_string(HTML_TEMPLATE)

@app.route('/upload', methods=['POST'])
def upload_file():
    if 'file' not in request.files:
        return jsonify({'error': 'No file part'}), 400
    file = request.files['file']
    if file.filename == '':
        return jsonify({'error': 'No selected file'}), 400
    if file and file.filename.endswith('.pdf'):
        filename = "uploaded_file.pdf"
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        file.save(filepath)
        
        # Start the background task
        socketio.start_background_task(process_pdf_task, filepath)
        
        return jsonify({'success': 'File uploaded, processing started.'})
    return jsonify({'error': 'Invalid file type, please upload a PDF'}), 400

@app.route('/download/<filename>')
def download_file(filename):
    filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
    return send_file(filepath, as_attachment=True)

# --- HTML Template ---
HTML_TEMPLATE = """
<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>PDF to Excel Extractor</title>
    <script src="https://cdn.tailwindcss.com"></script>
    <script src="https://cdnjs.cloudflare.com/ajax/libs/socket.io/4.7.5/socket.io.min.js"></script>
    <style>
        body { font-family: 'Inter', sans-serif; }
        .progress-bar-fill { transition: width 0.3s ease-in-out; }
    </style>
</head>
<body class="bg-gray-100 flex items-center justify-center min-h-screen">
    <div class="bg-white rounded-2xl shadow-xl p-8 md:p-12 w-full max-w-2xl mx-4">
        <div class="text-center">
            <h1 class="text-3xl md:text-4xl font-bold text-gray-800">PDF to Excel Extractor</h1>
            <p class="text-gray-500 mt-2">Upload a scanned PDF to extract tables into a formatted Excel file.</p>
        </div>

        <form id="upload-form" class="mt-8 space-y-6">
            <div>
                <label for="file-upload" class="block text-sm font-medium text-gray-700">PDF File</label>
                <div class="mt-2 flex justify-center px-6 pt-5 pb-6 border-2 border-gray-300 border-dashed rounded-md">
                    <div class="space-y-1 text-center">
                        <svg class="mx-auto h-12 w-12 text-gray-400" stroke="currentColor" fill="none" viewBox="0 0 48 48" aria-hidden="true">
                            <path d="M28 8H12a4 4 0 00-4 4v20m32-12v8m0 0v8a4 4 0 01-4 4H12a4 4 0 01-4-4v-4m32-4l-3.172-3.172a4 4 0 00-5.656 0L28 28M8 32l9.172-9.172a4 4 0 015.656 0L28 28m0 0l4 4m4-24h8m-4-4v8" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" />
                        </svg>
                        <div class="flex text-sm text-gray-600">
                            <label for="file-upload" class="relative cursor-pointer bg-white rounded-md font-medium text-indigo-600 hover:text-indigo-500 focus-within:outline-none focus-within:ring-2 focus-within:ring-offset-2 focus-within:ring-indigo-500">
                                <span>Upload a file</span>
                                <input id="file-upload" name="file" type="file" class="sr-only" accept=".pdf">
                            </label>
                            <p class="pl-1">or drag and drop</p>
                        </div>
                        <p id="file-name" class="text-xs text-gray-500">PDF up to 50MB</p>
                    </div>
                </div>
            </div>
            <button type="submit" id="submit-btn" class="w-full flex justify-center py-3 px-4 border border-transparent rounded-md shadow-sm text-sm font-medium text-white bg-indigo-600 hover:bg-indigo-700 focus:outline-none focus:ring-2 focus:ring-offset-2 focus:ring-indigo-500 disabled:bg-indigo-300">
                Process PDF
            </button>
        </form>

        <div id="progress-section" class="mt-8 hidden">
            <h2 class="text-lg font-medium text-gray-900">Processing...</h2>
            <div class="mt-4">
                <div class="bg-gray-200 rounded-full h-4 overflow-hidden">
                    <div id="progress-bar" class="bg-indigo-600 h-4 rounded-full progress-bar-fill" style="width: 0%;"></div>
                </div>
                <p id="progress-status" class="text-sm text-gray-600 mt-2 text-center">Initializing...</p>
            </div>
        </div>

        <div id="result-section" class="mt-8 text-center hidden">
             <a href="#" id="download-link" class="w-full inline-flex justify-center py-3 px-4 border border-transparent rounded-md shadow-sm text-sm font-medium text-white bg-green-600 hover:bg-green-700 focus:outline-none focus:ring-2 focus:ring-offset-2 focus:ring-green-500">
                Download Excel File
            </a>
            <button id="reset-btn" class="mt-4 w-full inline-flex justify-center py-3 px-4 border border-gray-300 rounded-md shadow-sm text-sm font-medium text-gray-700 bg-white hover:bg-gray-50">
                Process Another File
            </button>
        </div>
        
        <div id="error-section" class="mt-8 text-center hidden">
            <p class="text-red-600 font-medium">An Error Occurred</p>
            <p id="error-message" class="text-sm text-gray-600 mt-2"></p>
            <button id="error-reset-btn" class="mt-4 w-full inline-flex justify-center py-3 px-4 border border-gray-300 rounded-md shadow-sm text-sm font-medium text-gray-700 bg-white hover:bg-gray-50">
                Try Again
            </button>
        </div>

    </div>

    <script>
        const socket = io();
        const uploadForm = document.getElementById('upload-form');
        const submitBtn = document.getElementById('submit-btn');
        const fileInput = document.getElementById('file-upload');
        const fileNameDisplay = document.getElementById('file-name');
        
        const progressSection = document.getElementById('progress-section');
        const progressBar = document.getElementById('progress-bar');
        const progressStatus = document.getElementById('progress-status');
        
        const resultSection = document.getElementById('result-section');
        const downloadLink = document.getElementById('download-link');
        const resetBtn = document.getElementById('reset-btn');
        
        const errorSection = document.getElementById('error-section');
        const errorMessage = document.getElementById('error-message');
        const errorResetBtn = document.getElementById('error-reset-btn');

        fileInput.addEventListener('change', () => {
            if (fileInput.files.length > 0) {
                fileNameDisplay.textContent = fileInput.files[0].name;
            } else {
                fileNameDisplay.textContent = 'PDF up to 50MB';
            }
        });

        uploadForm.addEventListener('submit', async (e) => {
            e.preventDefault();
            if (fileInput.files.length === 0) {
                alert('Please select a PDF file to upload.');
                return;
            }

            submitBtn.disabled = true;
            submitBtn.textContent = 'Uploading...';
            uploadForm.classList.add('hidden');
            progressSection.classList.remove('hidden');

            const formData = new FormData();
            formData.append('file', fileInput.files[0]);

            try {
                const response = await fetch('/upload', {
                    method: 'POST',
                    body: formData
                });
                const result = await response.json();
                if (!response.ok) {
                    throw new Error(result.error || 'Upload failed');
                }
            } catch (error) {
                showError(error.message);
            }
        });

        socket.on('progress', (data) => {
            progressBar.style.width = data.percentage + '%';
            progressStatus.textContent = data.status;
        });

        socket.on('processing_complete', (data) => {
            progressSection.classList.add('hidden');
            if (data.download_url) {
                downloadLink.href = data.download_url;
                resultSection.classList.remove('hidden');
            } else {
                showError(data.error || 'An unknown error occurred.');
            }
        });
        
        function showError(message) {
            uploadForm.classList.add('hidden');
            progressSection.classList.add('hidden');
            resultSection.classList.add('hidden');
            errorMessage.textContent = message;
            errorSection.classList.remove('hidden');
        }

        function resetUI() {
            submitBtn.disabled = false;
            submitBtn.textContent = 'Process PDF';
            fileInput.value = '';
            fileNameDisplay.textContent = 'PDF up to 50MB';
            
            uploadForm.classList.remove('hidden');
            progressSection.classList.add('hidden');
            resultSection.classList.add('hidden');
            errorSection.classList.add('hidden');
            
            progressBar.style.width = '0%';
            progressStatus.textContent = 'Initializing...';
        }

        resetBtn.addEventListener('click', resetUI);
        errorResetBtn.addEventListener('click', resetUI);

    </script>
</body>
</html>
"""

if __name__ == '__main__':
    # Render provides the PORT environment variable.
    port = int(os.environ.get('PORT', 5000))
    socketio.run(app, host='0.0.0.0', port=port)
