import io
from fastapi import FastAPI, UploadFile, File, HTTPException
from fastapi.responses import StreamingResponse, FileResponse, HTMLResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from pathlib import Path

from .transform import generate_recap_excel_bytes
import base64

app = FastAPI(title="Récap Generator")

BASE_DIR = Path(__file__).resolve().parent
FRONTEND_DIR = BASE_DIR / 'frontend'

if FRONTEND_DIR.exists():
    app.mount('/static', StaticFiles(directory=str(FRONTEND_DIR)), name='static')


@app.get('/', response_class=HTMLResponse)
async def index():
    index_file = FRONTEND_DIR / 'index.html'
    if index_file.exists():
        return FileResponse(str(index_file))
    return HTMLResponse('<html><body><h3>Récap Generator</h3><p>Upload at <a href="/static/index.html">UI</a></p></body></html>')


@app.post('/generate-recap')
async def generate_recap(file: UploadFile = File(...), as_json: bool = False):
    if not file.filename.lower().endswith(('.xlsx', '.xlsm', '.xls')):
        raise HTTPException(status_code=400, detail='Please upload an Excel file (.xlsx)')
    contents = await file.read()
    try:
        out_bytes, unmapped, preview_data = generate_recap_excel_bytes(contents)
    except Exception as e:
        raise HTTPException(status_code=500, detail=f'Error processing file: {e}')
    if as_json:
        b64 = base64.b64encode(out_bytes).decode('ascii')
        return JSONResponse({
            'filename': 'generated_recap.xlsx',
            'file_base64': b64,
            'unmapped': unmapped,
            'preview': preview_data
        })

    stream = io.BytesIO(out_bytes)
    stream.seek(0)
    headers = {
        'Content-Disposition': 'attachment; filename=generated_recap.xlsx'
    }
    return StreamingResponse(stream, media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', headers=headers)
