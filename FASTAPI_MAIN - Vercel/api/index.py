"""FastAPI service for the Metro / Costco / Walmart / Loblaws / Sobeys cash application automation (FASTAPI_MAIN, Vercel entry point).

Every request sends three things: the customer, the raw remittance file and the open item report file.

POST /process_national_customers/upload  (multipart/form-data)
    customer           metro | costco | walmart | loblaws | sobeys (any letter case)
    raw_remittance     file: Metro .csv, Costco payment advice .pdf, Walmart Retail Link .xlsx, Loblaws .xlsx,
                       Sobeys .csv (as received) or .xlsx
    open_item_report   file: Oracle open item report .xlsx (sent the same way as the raw remittance)
    remittance_name    optional: the remittance's original file name, if the uploaded file was renamed
                       (Metro: CA5 / CA6 and the receipt date; Walmart: NAC<check>_<MMDDYY>)
    output             optional: excel (default, the output workbook) | json (summary) | base64 (summary + workbook)

POST /process_national_customers  (application/json): the same, with both files as base64 text:
    {"customer": "Costco",
     "remittance_name": "Costco Payment.PDF", "remittance_base64": "<base64>",
     "open_item_report_name": "open item report costco.xlsx", "open_item_report_base64": "<base64>",
     "output": "base64"}

The processing is exactly the automation in automation/ (copied from TEST_ENV); this file only wraps it.
The closed-invoice check (Oracle REST) runs when the Oracle login is available: the .env file next to automation/
(local runs) or the ORACLE_* environment variables (Vercel). The .env file itself is never deployed.
"""
import base64
import binascii
import os
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path
from urllib.parse import parse_qsl, urlencode

from fastapi import FastAPI, File, Form, Header, HTTPException, UploadFile
from fastapi.exceptions import RequestValidationError
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse
from pydantic import BaseModel, Field
from starlette.background import BackgroundTask
from starlette.exceptions import HTTPException as StarletteHTTPException

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "automation"))

from costco.engine import run_costco  # noqa: E402
from loblaws.engine import run_loblaws  # noqa: E402
from loblaws.parser import name_parts  # noqa: E402
from metro.engine import run_metro  # noqa: E402
from metro.parser import _region_code  # noqa: E402
from walmart.engine import run_walmart  # noqa: E402
from walmart.parser import check_from_name  # noqa: E402
from oracle_closed_invoices import settings_source  # noqa: E402
from sobeys.engine import run_sobeys  # noqa: E402
from sobeys.parser import name_parts as sobeys_eft  # noqa: E402

CUSTOMERS = ("costco", "metro", "walmart", "loblaws", "sobeys")
EXTENSIONS = {"metro": ".csv", "costco": ".pdf", "walmart": ".xlsx", "loblaws": ".xlsx", "sobeys": ".csv"}
MAX_UPLOAD_BYTES = int(os.environ.get("MAX_UPLOAD_MB", 25)) * 1024 * 1024   # Vercel itself stops at 4.5 MB
# Running locally: every output workbook is also saved here (handy when the browser can't download).
# Not on Vercel, where only /tmp is writable.
LOCAL_OUTPUT = None if os.environ.get("VERCEL") else ROOT / "Output"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

app = FastAPI(
    title="Bimbo National Customers - Cash Application (FASTAPI_MAIN)",
    version="2.0.0",
    description="Send the customer (Metro, Costco, Walmart, Loblaws or Sobeys), the raw remittance and the Oracle open item report; "
                "get the output workbook (Summary, Upload, Receipt, ..., Control_Checks). Same logic as TEST_ENV.",
)


class VercelPathMiddleware:
    """Puts back the path the caller asked for.

    vercel.json rewrites every request to the function /api/index and passes the original path in the query
    parameter __vpath. Depending on the project preset, Vercel hands the app either the original path or the
    rewrite destination (/api/index); in the second case the original path is restored from __vpath.
    """

    def __init__(self, asgi_app):
        self.app = asgi_app

    async def __call__(self, scope, receive, send):
        if scope["type"] == "http":
            query = parse_qsl(scope.get("query_string", b"").decode("latin-1"), keep_blank_values=True)
            vpath = next((v for k, v in query if k == "__vpath"), None)
            if vpath is not None or scope["path"].startswith("/api/index"):
                scope = dict(scope)
                scope["query_string"] = urlencode([(k, v) for k, v in query if k != "__vpath"]).encode("latin-1")
                if scope["path"].startswith("/api/index"):
                    path = "/" + (vpath or "").lstrip("/")
                    scope["path"], scope["raw_path"] = path, path.encode("utf-8")
        await self.app(scope, receive, send)


app.add_middleware(VercelPathMiddleware)

# Browser apps (e.g. Oracle Visual Builder) call the API from another domain, so CORS must allow it.
# CORS_ORIGINS = comma-separated list of allowed origins, e.g. https://<instance>.oraclecloud.com (default: any).
app.add_middleware(
    CORSMiddleware,
    allow_origins=[o.strip() for o in os.environ.get("CORS_ORIGINS", "*").split(",") if o.strip()],
    allow_methods=["GET", "POST", "OPTIONS"],
    allow_headers=["Content-Type", "X-API-Key"],
    expose_headers=["X-Controls", "X-Saved-To", "Content-Disposition"],
)


@app.exception_handler(StarletteHTTPException)
async def http_error(_request, exc):
    """Every error has the same JSON shape: {"status": "error", "code": 422, "detail": "..."}."""
    return JSONResponse({"status": "error", "code": exc.status_code, "detail": exc.detail},
                        status_code=exc.status_code, headers=getattr(exc, "headers", None))


@app.exception_handler(RequestValidationError)
async def validation_error(_request, exc):
    missing = ", ".join(".".join(str(x) for x in e["loc"][1:]) or "body" for e in exc.errors())
    return JSONResponse({"status": "error", "code": 422,
                         "detail": f"Request body is not valid; check these fields: {missing}"}, status_code=422)


def _base_name(value):
    return Path((value or "").strip().replace("\\", "/")).name


def remittance_file_name(cust, typed, uploaded, data=b""):
    """Name the remittance is saved under, as the automation would see it.

    Metro reads the region (CA5 / CA6) and the receipt date from the name, Walmart the check number and the date
    (WALMART_NAC<check>_<MMDDYY>); Costco and Loblaws read everything from the file (Loblaws falls back to
    LOBLAWS_NAC<EFT>_<MMDDYY>). The typed name wins if it carries that
    information, otherwise the uploaded file's own name. The right extension is added if it is missing.
    """
    names = [n for n in (_base_name(typed), _base_name(uploaded)) if n]
    if cust == "metro":
        name = next((n for n in names if _region_code(n)), names[0] if names else "remittance")
    elif cust == "walmart":
        name = next((n for n in names if check_from_name(n)), names[0] if names else "remittance")
    elif cust == "loblaws":
        name = next((n for n in names if name_parts(n)[0]), names[0] if names else "remittance")
    elif cust == "sobeys":
        name = next((n for n in names if sobeys_eft(n)), names[0] if names else "remittance")
    else:
        name = names[0] if names else "payment"
    ext = ".xlsx" if cust == "sobeys" and data[:2] == b"PK" else EXTENSIONS[cust]   # Sobeys: .csv or .xlsx
    if not name.lower().endswith(ext):
        name = (Path(name).stem if Path(name).suffix.lower() in (".csv", ".pdf", ".txt", ".xlsx", ".xls")
                else name) + ext
    return name


def check_remittance(cust, data):
    """The remittance must be what the customer sends: Costco a PDF, Metro a CSV, Walmart and Loblaws an Excel file."""
    is_pdf = data[:1024].lstrip().startswith(b"%PDF")
    is_xlsx = data[:2] == b"PK"
    if cust == "costco" and not is_pdf:
        raise HTTPException(400, "Customer is Costco, but the raw remittance is not a PDF. Costco sends its payment "
                                 "advice as a PDF.")
    if cust == "walmart" and not is_xlsx:
        raise HTTPException(400, "Customer is Walmart, but the raw remittance is not an Excel (.xlsx) file. Walmart "
                                 "sends a Retail Link .xlsx remittance.")
    if cust == "loblaws" and not is_xlsx:
        raise HTTPException(400, "Customer is Loblaws, but the raw remittance is not an Excel (.xlsx) file. Loblaws "
                                 "sends an .xlsx remittance (REMITTANCE SUMMARY / REMITTANCE records).")
    if cust == "sobeys":
        if is_pdf:
            raise HTTPException(400, "Customer is Sobeys, but the raw remittance is a PDF. Sobeys sends a .csv "
                                     "remittance (CAN_RMT_SOBEYAT-...) or the team's .xlsx copy.")
        if not is_xlsx:
            try:
                text = data.decode("utf-8-sig")
            except UnicodeDecodeError:
                raise HTTPException(400, "Customer is Sobeys, but the raw remittance is neither a .csv nor an "
                                         ".xlsx file.") from None
            if "REMITTANCE" not in text.upper():
                raise HTTPException(400, "This does not look like a Sobeys remittance CSV (no REMITTANCE records).")
    if cust == "metro":
        if is_pdf or is_xlsx:
            raise HTTPException(400, "Customer is Metro, but the raw remittance is not a .csv file. Metro sends a "
                                     ".csv remittance (CAN_RMT_METRODE-CA5/CA6-...).")
        try:
            text = data.decode("utf-8-sig")
        except UnicodeDecodeError:
            raise HTTPException(400, "Customer is Metro, but the raw remittance is not a text (.csv) file.") from None
        if "REMITTANCE" not in text.upper():
            raise HTTPException(400, "This does not look like a Metro remittance CSV (no REMITTANCE records).")


def check_open_items(name, data):
    if not data:
        raise HTTPException(400, f"The open item report '{name}' is empty.")
    if data[:2] != b"PK":
        raise HTTPException(400, f"The open item report '{name}' is not an Excel (.xlsx) file.")


def check_api_key(x_api_key):
    expected = os.environ.get("API_KEY")
    if expected and x_api_key != expected:
        raise HTTPException(status_code=401, detail="Missing or wrong X-API-Key header.")


@app.get("/")
def info():
    return {
        "service": "Bimbo National Customers - Cash Application (FASTAPI_MAIN)",
        "customers": list(CUSTOMERS),
        "inputs": {"customer": "metro | costco | walmart | loblaws | sobeys",
                   "raw_remittance": "file: Metro .csv, Costco .pdf, Walmart .xlsx, Loblaws .xlsx, Sobeys .csv or .xlsx",
                   "open_item_report": "file: Oracle open item report .xlsx"},
        "endpoints": {"POST /process_national_customers/upload": "form-data: customer, raw_remittance, "
                                                                 "open_item_report (+ remittance_name, output)",
                      "POST /process_national_customers": "JSON: customer, remittance_name, remittance_base64, "
                                                          "open_item_report_name, open_item_report_base64 "
                                                          "(+ output)",
                      "GET /health": "health check", "GET /docs": "interactive API documentation"},
        "closed_invoice_check": f"on (login from {settings_source()})" if settings_source()
                                else "off (no .env and no ORACLE_* environment variables)",
        "api_key_required": bool(os.environ.get("API_KEY")),
    }


@app.get("/health")
def health():
    return {"status": "ok"}


class ProcessRequest(BaseModel):
    """JSON input for POST /process_national_customers: the same fields as the form, with the files as base64."""
    customer: str = Field(..., description="metro, costco, walmart, loblaws or sobeys, in any letter case")
    remittance_name: str = Field(..., description="The remittance's file name, e.g. CAN_RMT_METRODE-CA6-RMT_2252_"
                                                  "202608271334.csv, Costco Payment.PDF or WALMART_NAC001469207_"
                                                  "081426 Remittance.xlsx")
    remittance_base64: str = Field(..., description="The raw remittance file, base64 encoded")
    open_item_report_name: str = Field("open_item_report.xlsx", description="The open item report's file name, "
                                                                           "e.g. open item report costco.xlsx")
    open_item_report_base64: str = Field(..., description="The open item report file (.xlsx), base64 encoded")
    output: str = Field("base64", description="base64 (default: JSON with the summary + the workbook as base64), "
                                              "json (summary only) or excel (the workbook as a download)")


def _decode(b64, what):
    b64 = (b64 or "").strip()
    if b64.startswith("data:") and "," in b64:
        b64 = b64.split(",", 1)[1]
    try:
        return base64.b64decode("".join(b64.split()), validate=True)
    except (binascii.Error, ValueError):
        raise HTTPException(400, f"{what} is not valid base64.") from None


@app.post("/process_national_customers/upload")
async def process_upload(
    customer: str = Form(..., description="metro, costco, walmart, loblaws or sobeys (any letter case)"),
    raw_remittance: UploadFile = File(..., description="Raw remittance file: Metro .csv, Costco .pdf, Walmart "
                                                       ".xlsx, Loblaws .xlsx or Sobeys .csv / .xlsx"),
    open_item_report: UploadFile = File(..., description="Open item report file: Oracle .xlsx"),
    remittance_name: str = Form("", description="Optional original remittance file name (Metro CA5 / CA6 and "
                                                "date, Walmart NAC<check>_<MMDDYY>)"),
    output: str = Form("excel", description="excel (default), json or base64"),
    x_api_key: str | None = Header(None),
):
    """Form-data input: customer, raw_remittance file, open_item_report file (+ optional remittance_name, output)."""
    check_api_key(x_api_key)
    return run_request(customer, remittance_name, raw_remittance.filename, await raw_remittance.read(),
                       open_item_report.filename or "open_item_report.xlsx", await open_item_report.read(), output)


@app.post("/process_national_customers")
def process_json(body: ProcessRequest, x_api_key: str | None = Header(None)):
    """JSON input, same processing and response as /process_national_customers/upload."""
    check_api_key(x_api_key)
    return run_request(body.customer, body.remittance_name, body.remittance_name,
                       _decode(body.remittance_base64, "remittance_base64"), body.open_item_report_name,
                       _decode(body.open_item_report_base64, "open_item_report_base64"), body.output)


def run_request(customer, typed_name, uploaded_name, data, oi_name, oi_data, output):
    """Shared by both endpoints: checks the input, runs the automation and builds the response."""
    cust = (customer or "").strip().casefold()
    if cust not in CUSTOMERS:
        raise HTTPException(400, f"Unknown customer '{customer}'. Use one of: {', '.join(CUSTOMERS)}.")
    if not data:
        raise HTTPException(400, "The raw remittance is empty.")
    if len(data) + len(oi_data) > MAX_UPLOAD_BYTES:
        raise HTTPException(413, f"The files are larger than {MAX_UPLOAD_BYTES // (1024 * 1024)} MB together.")
    check_remittance(cust, data)
    oi_name = _base_name(oi_name) or "open_item_report.xlsx"
    check_open_items(oi_name, oi_data)
    name = remittance_file_name(cust, typed_name, uploaded_name, data)
    if cust == "metro" and not _region_code(name):
        raise HTTPException(422, "Ontario or Quebec? The remittance name contains neither CA6 (Ontario) nor CA5 "
                                 "(Quebec), e.g. CAN_RMT_METRODE-CA6-RMT_2252_202608271334.csv. Send the original "
                                 "Metro file name in remittance_name.")

    work = Path(tempfile.mkdtemp(prefix="national_customers_"))  # /tmp on Vercel (the only writable place)
    try:
        remit = work / name
        remit.write_bytes(data)
        oi_path = work / f"oi_{Path(oi_name).stem}.xlsx"
        oi_path.write_bytes(oi_data)
        out_dir = work / "output"
        out_dir.mkdir()

        if cust == "metro":
            results = run_metro(remit, oi_path, out_dir)         # region from CA5 / CA6 in the name
            summary = [{"control": r["control"], "remittance_total": r["total"], "nac_reference": r["nac_ref"],
                        "nac_amount": r["nac"], "status_counts": r["status_counts"],
                        "controls": "ALL PASS" if r["controls"].all_pass else r["controls"].failed(),
                        "output_file_name": Path(r["path"]).name} for r in results]
            paths = [Path(r["path"]) for r in results]
        elif cust == "costco":
            r = run_costco(remit, oi_path, out_dir)
            summary = [{"payment": r["payment"], "remittance_total": r["total"], "status_counts": r["status_counts"],
                        "nac": {reg: {"reference": ref, "amount": amt} for reg, (ref, amt) in r["nac"].items()},
                        "controls": "ALL PASS" if r["controls"].all_pass else r["controls"].failed(),
                        "output_file_name": Path(r["path"]).name}]
            paths = [Path(r["path"])]
        elif cust == "loblaws":
            r = run_loblaws(remit, oi_path, out_dir)
            nac_ref, nac_amt = r["nac"]
            summary = [{"eft": r["eft"], "remittance_total": r["total"], "status_counts": r["status_counts"],
                        "nac": {"Atlantic": {"reference": nac_ref, "amount": nac_amt}},
                        "controls": "ALL PASS" if r["controls"].all_pass else r["controls"].failed(),
                        "output_file_name": Path(r["path"]).name}]
            paths = [Path(r["path"])]
        elif cust == "sobeys":
            r = run_sobeys(remit, oi_path, out_dir)
            summary = [{"eft": r["eft"], "remittance_total": r["total"], "status_counts": r["status_counts"],
                        "nac": {reg: {"reference": ref, "amount": amt} for reg, (ref, amt) in r["nac"].items()},
                        "controls": "ALL PASS" if r["controls"].all_pass else r["controls"].failed(),
                        "output_file_name": Path(r["path"]).name}]
            paths = [Path(r["path"])]
        else:
            r = run_walmart(remit, [oi_path], out_dir)
            summary = [{"check": r["check"], "remittance_total": r["total"], "status_counts": r["status_counts"],
                        "nac": {reg: {"reference": ref, "amount": amt} for reg, (ref, amt) in r["nac"].items()},
                        "controls": "ALL PASS" if r["controls"].all_pass else r["controls"].failed(),
                        "output_file_name": Path(r["path"]).name}]
            paths = [Path(r["path"])]
    except HTTPException:
        shutil.rmtree(work, ignore_errors=True)
        raise
    except (ValueError, KeyError) as exc:          # bad / unexpected input file
        shutil.rmtree(work, ignore_errors=True)
        raise HTTPException(422, f"Could not process the files: {exc}") from exc
    except BaseException as exc:                   # includes SystemExit raised by the automation
        shutil.rmtree(work, ignore_errors=True)
        raise HTTPException(500, f"Processing failed: {exc}") from exc

    saved = []
    if LOCAL_OUTPUT is not None:
        LOCAL_OUTPUT.mkdir(exist_ok=True)
        for p in paths:
            shutil.copy2(p, LOCAL_OUTPUT / p.name)
            saved.append(f"Output/{p.name}")

    mode = (output or "").strip().lower()
    controls = "; ".join(s["controls"] if isinstance(s["controls"], str) else "FAILED: " + ", ".join(s["controls"])
                         for s in summary)
    info = {"status": "success", "customer": cust, "input_file": name, "open_item_report": oi_name,
            "controls": controls, "results": summary, "saved_locally": saved}
    if mode == "json":
        shutil.rmtree(work, ignore_errors=True)
        return JSONResponse(info)

    if len(paths) == 1:
        out_path, content_type = paths[0], XLSX
    else:                                                     # one Metro file holding several payments
        out_path, content_type = work / f"{Path(name).stem}_outputs.zip", "application/zip"
        with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as z:
            for p in paths:
                z.write(p, p.name)
    if mode == "base64":            # JSON with the workbook inside (Oracle Visual Builder / other REST clients)
        file_b64 = base64.b64encode(out_path.read_bytes()).decode("ascii")
        shutil.rmtree(work, ignore_errors=True)
        return JSONResponse({**info, "output_file_name": out_path.name, "content_type": content_type,
                             "file_base64": file_b64})
    headers = {"X-Controls": controls[:500]}
    if saved:
        headers["X-Saved-To"] = "; ".join(saved)
    return FileResponse(out_path, media_type=content_type, filename=out_path.name, headers=headers,
                        background=BackgroundTask(shutil.rmtree, work, ignore_errors=True))
