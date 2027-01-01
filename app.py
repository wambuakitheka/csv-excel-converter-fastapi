from pathlib import Path

from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import Response
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from starlette.middleware.trustedhost import TrustedHostMiddleware

from services.converter import (
    ConversionError,
    MAX_BYTES,
    csv_to_excel,
    excel_to_csv,
    inspect_file,
)

ROOT = Path(__file__).resolve().parent

app = FastAPI(
    title="WambuLabs Spreadsheet Converter",
    docs_url=None,
    redoc_url=None,
    openapi_url=None,
)

app.add_middleware(
    TrustedHostMiddleware,
    allowed_hosts=["127.0.0.1", "localhost"],
)

templates = Jinja2Templates(directory=ROOT / "templates")


@app.middleware("http")
async def headers(request, call_next):
    response = await call_next(request)
    response.headers["Cache-Control"] = "no-store"
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["Content-Security-Policy"] = (
        "default-src 'self'; style-src 'self' 'unsafe-inline'; "
        "frame-ancestors 'none'; base-uri 'none'"
    )
    return response


def page(request, name, **context):
    return templates.TemplateResponse(
        request=request,
        name=name + ".html",
        context={"page": name, **context},
    )


async def upload(file, allowed):
    try:
        extension = Path(file.filename or "").suffix.lower()

        if extension not in allowed:
            raise ConversionError("Unsupported file extension.")

        raw = await file.read(MAX_BYTES + 1)

        if len(raw) > MAX_BYTES:
            raise ConversionError("Upload exceeds 5 MiB.")

        if not raw:
            raise ConversionError("The uploaded file is empty.")

        return raw, extension

    finally:
        await file.close()


@app.get("/")
def dashboard(request: Request):
    return page(request, "dashboard")


@app.get("/csv-to-excel")
def csv_page(request: Request):
    return page(request, "csv")


@app.get("/excel-to-csv")
def excel_page(request: Request):
    return page(request, "excel")


@app.get("/inspect")
def inspector_page(request: Request):
    return page(request, "inspect")


@app.get("/help")
def help_page(request: Request):
    return page(request, "help")


@app.post("/convert/csv-to-excel")
async def convert_csv(
    file: UploadFile = File(...),
    delimiter: str = Form("comma"),
):
    try:
        raw, _ = await upload(file, {".csv"})
        result = csv_to_excel(raw, delimiter)

    except ConversionError as exc:
        raise HTTPException(400, str(exc))

    return Response(
        result,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="converted.xlsx"'},
    )


@app.post("/convert/excel-to-csv")
async def convert_excel(
    file: UploadFile = File(...),
    sheet: int = Form(1, ge=1),
    delimiter: str = Form("comma"),
):
    try:
        raw, _ = await upload(file, {".xlsx"})
        result = excel_to_csv(raw, sheet, delimiter)

    except ConversionError as exc:
        raise HTTPException(400, str(exc))

    return Response(
        result,
        media_type="text/csv; charset=utf-8",
        headers={"Content-Disposition": 'attachment; filename="converted.csv"'},
    )


@app.post("/inspect")
async def inspect(
    request: Request,
    file: UploadFile = File(...),
    delimiter: str = Form("comma"),
    sheet: int = Form(1, ge=1),
):
    try:
        raw, extension = await upload(file, {".csv", ".xlsx"})
        result = inspect_file(raw, extension, delimiter, sheet)

        return page(request, "inspect", result=result)

    except ConversionError as exc:
        return page(request, "inspect", error=str(exc))


app.mount("/static", StaticFiles(directory=ROOT / "static"), name="static")
