from fastapi import FastAPI, Request, UploadFile, File
from fastapi.responses import HTMLResponse, StreamingResponse
from io import BytesIO
import openpyxl
import time
import pandas as pd
from urllib.parse import quote

app = FastAPI()

HTML_PAGE = """
<!DOCTYPE html>
<html>
<head>
    <meta charset="UTF-8">
    <title>XLSX Processor</title>
    <style>
        body { font-family: Arial, sans-serif; margin: 40px; }
        .drop-zone {
            border: 2px dashed #aaa;
            border-radius: 10px;
            padding: 40px;
            text-align: center;
            color: #aaa;
            margin-bottom: 20px;
            transition: 0.3s;
        }
        .drop-zone.dragover {
            border-color: #333;
            color: #333;
            background: #f0f0f0;
        }
        .form-group { margin-bottom: 15px; }
        button { padding: 10px 20px; font-size: 16px; }
    </style>
</head>
<body>
    <h2>Upload Excel file for processing</h2>

    <div id="dropZone" class="drop-zone">
        <p>Drag and drop an .xlsx file here</p>
        <p>or</p>
    </div>

    <form id="uploadForm" method="POST" enctype="multipart/form-data">
        <div class="form-group">
            <input type="file" id="fileInput" name="file" accept=".xlsx" required/>
        </div>
        <button type="submit">Process and Download</button>
    </form>

    <script>
        const dropZone = document.getElementById('dropZone');
        const fileInput = document.getElementById('fileInput');
        const form = document.getElementById('uploadForm');

        dropZone.addEventListener('dragover', (e) => {
            e.preventDefault();
            dropZone.classList.add('dragover');
        });

        dropZone.addEventListener('dragleave', () => {
            dropZone.classList.remove('dragover');
        });

        dropZone.addEventListener('drop', (e) => {
            e.preventDefault();
            dropZone.classList.remove('dragover');

            const files = e.dataTransfer.files;
            if (files.length === 0) return;
            const file = files[0];
            if (!file.name.endsWith('.xlsx')) {
                alert('Please drop an .xlsx file');
                return;
            }
            uploadFile(file);
        });

        form.addEventListener('submit', (e) => {
            e.preventDefault();
            const file = fileInput.files[0];
            if (!file) {
                alert('Please select a file');
                return;
            }
            uploadFile(file);
        });

        async function uploadFile(file) {
            const formData = new FormData();
            formData.append('file', file);

            try {
                const response = await fetch('/', {
                    method: 'POST',
                    body: formData
                });

                if (!response.ok) {
                    const text = await response.text();
                    alert('Error: ' + text);
                    return;
                }

                const blob = await response.blob();
                const url = window.URL.createObjectURL(blob);
                const a = document.createElement('a');
                a.href = url;
                a.download = 'Справка_о_доходах.xlsx';  // можно изменить имя
                document.body.appendChild(a);
                a.click();
                window.URL.revokeObjectURL(url);
                a.remove();
            } catch (err) {
                alert('Upload failed: ' + err.message);
            }
        }
    </script>
</body>
</html>
"""

@app.get("/")
async def upload_page():
    return HTMLResponse(content=HTML_PAGE)

@app.post("/")
async def process_file(file: UploadFile = File(...)):
    if file.filename == "":
        return HTMLResponse(content="<h3>No file selected</h3>", status_code=400)

    contents = await file.read()

    # --- Ваша обработка ---
    # Загружаем шаблон справки (файл должен лежать по указанному пути на сервере)
    xl_cert = openpyxl.load_workbook('resources/blanks/Справка о доходах, ШАБЛОН.xlsx')
    sheet_cert = xl_cert.sheetnames[0]

    app_df = pd.read_excel(BytesIO(contents), header=1, engine='openpyxl')
    app_df.columns = ['param1', 'value1', 'param2', 'value2']

    fio = app_df.loc[0, 'value2']
    birthdate = app_df.loc[1, 'value2']
    passport = 'серия ' + str(app_df.loc[6, 'value2'])[:4] + ' номер ' + str(app_df.loc[6, 'value2'])[4:]
    passport_name = app_df.loc[7, 'value2']
    passport_code = app_df.loc[9, 'value2'][:3] + '-' + app_df.loc[9, 'value2'][3:]
    passport_date = app_df.loc[10, 'value2']
    inn_client = app_df.loc[29, 'value2']
    mobile_number = app_df.loc[12, 'value2']
    company_number = app_df.loc[14, 'value2']
    if 'Название компании:' in app_df.loc[17, 'value1'].lower():
        company_name = app_df.loc[17, 'value1'].split('Название компании:')[1].strip()
    else:
        company_name = app_df.loc[17, 'value1'].strip()
    company_address = app_df.loc[20, 'value1']
    job_position = app_df.loc[23, 'value1']
    avg_income = int(int(app_df.loc[23, 'value2']) / 0.87)
    cert_date = f'{time.localtime().tm_mday}-{time.localtime().tm_mon}-{time.localtime().tm_year}'

    worksheet = xl_cert[sheet_cert]
    # Данные о клиенте
    worksheet.cell(row=5, column=4, value=fio)
    worksheet.cell(row=6, column=4, value=birthdate)
    worksheet.cell(row=7, column=4, value=passport)
    worksheet.cell(row=8, column=4, value=passport_name)
    worksheet.cell(row=9, column=4, value=passport_date)
    worksheet.cell(row=10, column=4, value=passport_code)
    worksheet.cell(row=11, column=4, value=inn_client)
    # Данные о месте работы
    worksheet.cell(row=15, column=4, value=company_name)
    worksheet.cell(row=16, column=4, value=company_address)
    worksheet.cell(row=17, column=4, value=job_position)
    worksheet.cell(row=21, column=4, value=company_number)
    worksheet.cell(row=25, column=4, value=avg_income)
    worksheet.cell(row=40, column=4, value=cert_date)

    # Сохраняем готовый документ в память
    output = BytesIO()
    xl_cert.save(output)
    output.seek(0)

    # Закрываем книгу шаблона – важно!
    xl_cert.close()

    # Безопасное имя файла для заголовка
    filename = "Справка_о_доходах.xlsx"
    encoded_filename = quote(filename)  # кодируем кириллицу в %XX

    # Отдаём файл на скачивание
    return StreamingResponse(
        output,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={
            "Content-Disposition": f"attachment; filename*=UTF-8''{encoded_filename}"
        }
    )