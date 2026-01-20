import base64
import io
import zipfile
import re
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import List, Tuple
from urllib.parse import quote

from fastapi import FastAPI, File, HTTPException, Request, UploadFile
from fastapi.responses import HTMLResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from pdfminer.pdfparser import PDFSyntaxError

from pdf2xlsx_invoice_batch_v8 import parse_pdf, render_to_xlsx

app = FastAPI(title="TAS parser", docs_url=None, redoc_url=None)

base_dir = Path(__file__).resolve().parent
templates = Jinja2Templates(directory=str(base_dir / "templates"))
app.mount("/static", StaticFiles(directory=str(base_dir / "static")), name="static")


@app.get("/", response_class=HTMLResponse)
async def index(request: Request):
    return templates.TemplateResponse(
        "index.html",
        {
            "request": request,
            "title": "TAS parser",
        },
    )


def _convert_files(files: List[UploadFile]) -> StreamingResponse:
    converted, _, _, resp = _convert_internal(files)
    # legacy: only file stream
    return resp


def _content_disposition(filename: str) -> dict:
    ascii_name = re.sub(r'[^A-Za-z0-9._-]', '_', filename)
    quoted = quote(filename)
    return {"Content-Disposition": f"attachment; filename=\"{ascii_name}\"; filename*=UTF-8''{quoted}"}


def _convert_internal(files: List[UploadFile]) -> Tuple[List[dict], bytes, str, StreamingResponse]:
    if not files:
        raise HTTPException(status_code=400, detail="Chưa chọn file PDF nào.")

    with TemporaryDirectory() as tmpdir:
        tmpdir_path = Path(tmpdir)
        converted = []
        results = []

        for f in files:
            filename = f.filename or "unnamed.pdf"
            if not filename.lower().endswith(".pdf"):
                results.append({"file": filename, "status": "error", "message": "Không phải PDF"})
                continue

            pdf_path = tmpdir_path / filename
            pdf_path.write_bytes(f.file.read())

            try:
                data = parse_pdf(pdf_path)
            except PDFSyntaxError:
                results.append({"file": filename, "status": "error", "message": "PDF không hợp lệ"})
                continue
            except Exception as e:
                results.append({"file": filename, "status": "error", "message": str(e)})
                continue

            xlsx_path = pdf_path.with_suffix(".xlsx")
            render_to_xlsx(data, xlsx_path)
            converted.append((filename, xlsx_path.read_bytes()))
            results.append({"file": filename, "status": "ok", "message": "Thành công"})

    if not converted:
        raise HTTPException(status_code=400, detail="Không có file nào được xử lý thành công.")

    if len(converted) == 1:
        pdf_name, content = converted[0]
        xlsx_name = Path(pdf_name).with_suffix(".xlsx").name
        headers = _content_disposition(xlsx_name)
        resp = StreamingResponse(
            io.BytesIO(content),
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers=headers,
        )
        return results, content, xlsx_name, resp

    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for pdf_name, content in converted:
            xlsx_name = Path(pdf_name).with_suffix(".xlsx").name
            zf.writestr(xlsx_name, content)
    zip_buffer.seek(0)
    zip_bytes = zip_buffer.read()
    headers = _content_disposition("tas_parser_out.zip")
    resp = StreamingResponse(io.BytesIO(zip_bytes), media_type="application/zip", headers=headers)
    return results, zip_bytes, "tas_parser_out.zip", resp


@app.post("/convert")
async def convert(files: List[UploadFile] = File(...)):
    return _convert_files(files)


@app.post("/convert_json")
async def convert_json(files: List[UploadFile] = File(...)):
    results, payload, filename, _ = _convert_internal(files)
    mime = "application/zip" if filename.endswith(".zip") else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    encoded = base64.b64encode(payload).decode("ascii")
    return {"results": results, "file_name": filename, "mime": mime, "data_base64": encoded}
