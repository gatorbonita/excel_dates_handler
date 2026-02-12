from flask import Flask, request, send_file, render_template_string, Response
import openpyxl
from datetime import datetime
import re
import os

app = Flask(__name__)

HTML = '''<!DOCTYPE html>
<html>
<head>
    <title>Dr. Will's Excel Dates Fix</title>
    <link rel="icon" href="/icon" type="image/jpeg">
    <style>
        * { box-sizing: border-box; margin: 0; padding: 0; }
        body { font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;
               background: linear-gradient(135deg, #9b59b6 0%, #8e44ad 100%);
               min-height: 100vh; display: flex; justify-content: center; align-items: center; padding: 20px; }
        .container { background: white; padding: 50px 45px; border-radius: 24px;
                     box-shadow: 0 20px 60px rgba(0,0,0,0.3); width: 100%; max-width: 520px; }
        .logo { text-align: center; margin-bottom: 15px; }
        .logo img { width: 80px; height: 80px; border-radius: 50%; box-shadow: 0 8px 25px rgba(0,0,0,0.2); }
        h1 { text-align: center; color: #333; margin-bottom: 5px; font-size: 22px; }
        .subtitle { text-align: center; color: #888; font-size: 14px; margin-bottom: 25px; }
        .file-input { width: 100%; padding: 15px; border: 2px dashed #ddd; border-radius: 10px;
                      font-size: 15px; margin-bottom: 15px; background: #fafafa; }
        .file-input:hover { border-color: #9b59b6; background: #f5f0fa; }
        input[type="text"] { width: 100%; padding: 15px; border: 2px solid #eee; border-radius: 10px;
                font-size: 15px; margin-bottom: 15px; }
        input[type="text"]:focus { outline: none; border-color: #9b59b6; }
        .btn { width: 100%; padding: 15px; border: none; border-radius: 10px;
               font-size: 15px; cursor: pointer; color: white; font-weight: bold;
               background: linear-gradient(135deg, #9b59b6 0%, #8e44ad 100%); }
        .btn:hover { transform: translateY(-2px); box-shadow: 0 5px 20px rgba(155, 89, 182, 0.4); }
        .btn:disabled { opacity: 0.5; cursor: not-allowed; transform: none; }
        .status { margin-top: 20px; padding: 15px; border-radius: 10px; display: none; text-align: center; }
        .status.show { display: block; }
        .status.success { background: #d4edda; color: #155724; }
        .status.error { background: #f8d7da; color: #721c24; }
        .status.info { background: #d1ecf1; color: #0c5460; }
        .footer { margin-top: 30px; padding-top: 20px; border-top: 1px solid #eee; text-align: center; }
        .info-text { font-size: 13px; color: #888; margin-bottom: 15px; text-align: center; }
    </style>
</head>
<body>
    <div class="container">
        <div class="logo">
            <img src="/icon" alt="Dr. Will">
        </div>
        <h1>Dr. Will's Excel Dates Fix</h1>
        <p class="subtitle">Fix mixed date formats in Excel files</p>

        <form id="uploadForm" method="post" enctype="multipart/form-data">
            <p class="info-text">Upload your .xlsx file</p>
            <input type="file" name="file" accept=".xlsx" class="file-input" required>

            <p class="info-text">Column letter (leave empty to auto-detect)</p>
            <input type="text" name="column" placeholder="e.g., A, B, C">

            <button type="submit" class="btn" id="submitBtn">Fix Dates</button>
        </form>

        <div id="status" class="status"></div>

        <div class="footer">
            <p class="info-text" style="margin-top: 20px;">
                Automatically fixes dates that are stored as text<br>
                or incorrectly interpreted as dd/mm instead of mm/dd
            </p>
        </div>
    </div>
    <script>
        document.getElementById('uploadForm').onsubmit = async function(e) {
            e.preventDefault();
            const formData = new FormData(this);
            const btn = document.getElementById('submitBtn');
            const status = document.getElementById('status');
            
            btn.disabled = true;
            btn.textContent = 'Processing...';
            status.className = 'status';
            status.innerHTML = '';
            
            try {
                const response = await fetch('/', {
                    method: 'POST',
                    body: formData
                });
                
                const contentType = response.headers.get('content-type');
                
                if (contentType && contentType.includes('application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')) {
                    const blob = await response.blob();
                    const url = URL.createObjectURL(blob);
                    const a = document.createElement('a');
                    a.href = url;
                    a.download = response.headers.get('content-disposition')?.match(/filename="(.+)"/)[1] || 'fixed_file.xlsx';
                    a.click();
                    URL.revokeObjectURL(url);
                    
                    status.className = 'status show success';
                    status.innerHTML = 'Done! File downloaded to your downloads folder.';
                } else {
                    const text = await response.text();
                    throw new Error(text);
                }
            } catch (e) {
                status.className = 'status show error';
                status.innerHTML = 'Fail: ' + e.message;
            }
            
            btn.disabled = false;
            btn.textContent = 'Fix Dates';
        };
    </script>
</body>
</html>
'''

def detect_date_column(ws):
    for col in range(1, ws.max_column + 1):
        date_count = 0
        total = 0
        for row in range(2, min(ws.max_row + 1, 20)):
            cell = ws.cell(row=row, column=col)
            val = cell.value
            if val is None:
                continue
            total += 1
            if isinstance(val, datetime):
                date_count += 1
            elif isinstance(val, str):
                if re.match(r'^\d{1,2}/\d{1,2}/\d{4}$', val.strip()):
                    date_count += 1
        if total > 0 and date_count / total > 0.5:
            return col
    return None

def column_letter_to_index(col_letter):
    col_letter = col_letter.upper().strip()
    result = 0
    for char in col_letter:
        result = result * 26 + (ord(char) - ord('A') + 1)
    return result

@app.route('/', methods=['GET', 'POST'])
def index():
    if request.method == 'POST':
        file = request.files['file']
        if file:
            filename = file.filename
            filepath = 'temp_upload.xlsx'
            file.save(filepath)
            
            try:
                wb = openpyxl.load_workbook(filepath)
                ws = wb.active
                
                col_input = request.form.get('column', '').strip()
                
                if col_input:
                    col_idx = column_letter_to_index(col_input)
                else:
                    col_idx = detect_date_column(ws)
                    if col_idx is None:
                        col_idx = 1
                
                fixed_count = 0
                for row in range(2, ws.max_row + 1):
                    cell = ws.cell(row=row, column=col_idx)
                    val = cell.value
                    
                    if val is None:
                        continue
                    
                    if isinstance(val, datetime):
                        fmt = cell.number_format or ''
                        if 'dd/mm' in fmt.lower() or 'd/m' in fmt.lower():
                            m, d = val.month, val.day
                            cell.value = datetime(val.year, d, m)
                            fixed_count += 1
                        cell.number_format = 'mm/dd/yyyy'
                    
                    elif isinstance(val, str):
                        parts = val.strip().split('/')
                        if len(parts) == 3:
                            try:
                                n1, n2, y = int(parts[0]), int(parts[1]), int(parts[2])
                                if y < 100:
                                    y = 2000 + y if y < 50 else 1900 + y
                                if n1 <= 12 and n2 <= 12:
                                    cell.value = datetime(y, n1, n2)
                                elif n1 <= 12:
                                    cell.value = datetime(y, n1, n2)
                                else:
                                    cell.value = datetime(y, n2, n1)
                                cell.number_format = 'mm/dd/yyyy'
                                fixed_count += 1
                            except:
                                pass
                
                output_filename = f'fixed_{filename}'
                wb.save(output_filename)
                
                with open(output_filename, 'rb') as f:
                    data = f.read()
                
                os.remove(output_filename)
                
                response = Response(data, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                response.headers['Content-Disposition'] = f'attachment; filename="{output_filename}"'
                return response
                
            except Exception as e:
                return str(e), 500
            finally:
                if os.path.exists(filepath):
                    os.remove(filepath)
    
    return render_template_string(HTML)

@app.route('/icon')
def icon():
    if os.path.exists('Dr. Will.jfif'):
        return send_file('Dr. Will.jfif', mimetype='image/jpeg')
    return '', 404

if __name__ == '__main__':
    p = int(os.environ.get('PORT', 5000))
    print(f'Port {p}')
    app.run(host='0.0.0.0', port=p, debug=False)
