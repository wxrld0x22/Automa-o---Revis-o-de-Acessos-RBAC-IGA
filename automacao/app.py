from fastapi import FastAPI, UploadFile, File, HTTPException, Request
from fastapi.responses import FileResponse, HTMLResponse
from fastapi.staticfiles import StaticFiles
from fastapi.middleware.cors import CORSMiddleware
from starlette.background import BackgroundTask
from starlette.middleware.base import BaseHTTPMiddleware

import tempfile, shutil, os, glob, logging, threading
from typing import Iterable, List, Union

from gerar_acessos import executar_mapeamento_acessos
from gerar_grupos_telas_uxc import executar_grupos_uxc

# ----- logging e constantes -----
logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
logger = logging.getLogger("mapsec")

CHDIR_LOCK = threading.Lock()
ALLOWED_EXT = {".xlsx"}
MAX_UPLOAD_MB = 20
MAX_UPLOAD_BYTES = MAX_UPLOAD_MB * 1024 * 1024
API_KEY = os.getenv("MAPSEC_API_KEY")  # opcional

app = FastAPI(title="MapSec Identity API")

# CORS para localhost (ajuste se publicar em outro domínio/porta)
app.add_middleware(
    CORSMiddleware,
    allow_origins=["http://127.0.0.1:8000", "http://localhost:8000"],
    allow_credentials=False,
    allow_methods=["POST", "GET", "OPTIONS"],
    allow_headers=["*"],
)

# Security Headers com CSP compatível com JS inline e download blob:
class SecurityHeadersMiddleware(BaseHTTPMiddleware):
    async def dispatch(self, request, call_next):
        resp = await call_next(request)
        resp.headers.setdefault(
            "Content-Security-Policy",
            "default-src 'self' blob:; "
            "img-src 'self' data: blob:; "
            "style-src 'self' 'unsafe-inline'; "
            "script-src 'self' 'unsafe-inline'; "
            "connect-src 'self'; "
            "font-src 'self' data:; "
            "object-src 'none'; "
            "frame-ancestors 'none'; "
            "base-uri 'self'; "
            "form-action 'self'"
        )
        resp.headers.setdefault("X-Frame-Options", "DENY")
        resp.headers.setdefault("X-Content-Type-Options", "nosniff")
        resp.headers.setdefault("Referrer-Policy", "no-referrer")
        resp.headers.setdefault("Strict-Transport-Security", "max-age=63072000; includeSubDomains; preload")
        return resp

app.add_middleware(SecurityHeadersMiddleware)

app.mount("/static", StaticFiles(directory="static"), name="static")


@app.get("/", response_class=HTMLResponse)
def home():
    with open("static/index.html", "r", encoding="utf-8") as f:
        return f.read()


# ----- utilitários -----
def _mk_workdir() -> str:
    return tempfile.mkdtemp(prefix="mapsec_")

def _ensure_allowed(file: UploadFile):
    ext = os.path.splitext(file.filename or "")[1].lower()
    if ext not in ALLOWED_EXT:
        raise HTTPException(status_code=400, detail="Formato inválido: envie arquivos .xlsx")

def _save_upload(file: UploadFile, dest_path: str, max_bytes: int = MAX_UPLOAD_BYTES):
    _ensure_allowed(file)
    total = 0
    with open(dest_path, "wb") as out:
        while True:
            chunk = file.file.read(1024 * 1024)  # 1 MB
            if not chunk:
                break
            total += len(chunk)
            if total > max_bytes:
                out.close()
                try:
                    os.remove(dest_path)
                except:
                    pass
                raise HTTPException(status_code=413, detail=f"Arquivo muito grande (> {MAX_UPLOAD_MB} MB)")
            out.write(chunk)
    file.file.close()

def _to_list_paths(x: Union[str, Iterable]) -> List[str]:
    if not x:
        return []
    if isinstance(x, str):
        return [x]
    try:
        return [p for p in x if isinstance(p, str)]
    except TypeError:
        return []

def _pick_output_xlsx(prefer: List[str], search_dir: str) -> str:
    for p in prefer:
        if not p:
            continue
        path = p if os.path.isabs(p) else os.path.join(search_dir, p)
        if os.path.exists(path) and path.lower().endswith(".xlsx"):
            return path
    candidates = glob.glob(os.path.join(search_dir, "*.xlsx"))
    if candidates:
        candidates.sort(key=lambda x: os.path.getmtime(x), reverse=True)
        return candidates[0]
    return ""

def _check_key(request: Request):
    if not API_KEY:
        return
    if request.headers.get("x-api-key") != API_KEY:
        raise HTTPException(status_code=401, detail="Unauthorized")


# ----- estilização do Excel -----
def beautify_excel(xlsx_path: str, table_style: str = "TableStyleMedium2") -> None:
    """Tabela com listras, congelar cabeçalho, bordas, auto largura + wrap; centralização vertical geral; cabeçalho e colunas A/E centralizados."""
    try:
        if not (xlsx_path and os.path.exists(xlsx_path) and xlsx_path.lower().endswith(".xlsx")):
            return
        from openpyxl import load_workbook
        from openpyxl.worksheet.table import Table, TableStyleInfo
        from openpyxl.utils import get_column_letter, range_boundaries
        from openpyxl.styles import Border, Side, Alignment

        wb = load_workbook(xlsx_path)
        t_counter = 1
        long_keywords = ("desc", "observa", "justi", "coment", "motivo", "detal")

        for ws in wb.worksheets:
            dim = ws.calculate_dimension()
            min_col, min_row, max_col, max_row = range_boundaries(dim)
            if max_row < 1 or max_col < 1:
                continue

            ws.freeze_panes = "A2"
            start = f"{get_column_letter(min_col)}{min_row}"
            end   = f"{get_column_letter(max_col)}{max_row}"
            ref   = f"{start}:{end}"

            if ws.tables:
                first_tbl = next(iter(ws.tables.values()))
                first_tbl.ref = ref
                first_tbl.tableStyleInfo = TableStyleInfo(
                    name=table_style, showFirstColumn=False, showLastColumn=False,
                    showRowStripes=True, showColumnStripes=False
                )
            else:
                try:
                    tbl = Table(displayName=f"MapSecTable{t_counter}", ref=ref)
                    t_counter += 1
                    tbl.tableStyleInfo = TableStyleInfo(
                        name=table_style, showFirstColumn=False, showLastColumn=False,
                        showRowStripes=True, showColumnStripes=False
                    )
                    ws.add_table(tbl)
                except ValueError:
                    pass

            thin = Side(style="thin", color="FFCBD5E1")
            border = Border(left=thin, right=thin, top=thin, bottom=thin)
            for row in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
                for cell in row:
                    cell.border = border

            headers = [ws.cell(row=min_row, column=c).value or "" for c in range(min_col, max_col + 1)]
            norm_headers = [str(h).strip().lower() for h in headers]

            sample_limit = min(max_row, 2000)
            for col_idx in range(min_col, max_col + 1):
                col_letter = get_column_letter(col_idx)
                header_val = ws.cell(row=min_row, column=col_idx).value
                max_len = len(str(header_val)) if header_val is not None else 0
                long_txt_count = 0
                for r in range(min_row + 1, sample_limit + 1):
                    v = ws.cell(row=r, column=col_idx).value
                    if v is None:
                        continue
                    s = str(v)
                    l = len(s)
                    if l > max_len:
                        max_len = l
                    if l >= 40:
                        long_txt_count += 1

                width = max(12, min(max_len + 2, 72))
                ws.column_dimensions[col_letter].width = width

                header_txt = norm_headers[col_idx - min_col] if (col_idx - min_col) < len(norm_headers) else ""
                looks_long = any(k in header_txt for k in long_keywords) or width >= 28 or long_txt_count >= 3
                if looks_long:
                    align = Alignment(wrap_text=True, vertical="center")
                    for r in range(min_row, max_row + 1):
                        ws.cell(row=r, column=col_idx).alignment = align

            for row in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
                for cell in row:
                    al = cell.alignment or Alignment()
                    cell.alignment = Alignment(horizontal=al.horizontal, vertical="center",
                                               wrap_text=al.wrap_text, shrink_to_fit=al.shrink_to_fit)

            for c in range(min_col, max_col + 1):
                ws.cell(row=min_row, column=c).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

            for tc in (1, 5):  # colunas A e E
                if min_col <= tc <= max_col:
                    for r in range(min_row + 1, max_row + 1):
                        al = (ws.cell(row=r, column=tc).alignment or Alignment())
                        ws.cell(row=r, column=tc).alignment = Alignment(horizontal="center", vertical="center", wrap_text=al.wrap_text)

        wb.save(xlsx_path)
    except Exception:
        logger.exception("Falha ao estilizar Excel")


# ----- RBAC -----
@app.post("/analyze/rbac")
def analyze_rbac(request: Request, grupos_usuario: UploadFile = File(...), dados_sistema: UploadFile = File(...)):
    _check_key(request)
    workdir = _mk_workdir()
    try:
        gu_path = os.path.join(workdir, "grupos_usuario.xlsx")
        ds_path = os.path.join(workdir, "dados_sistema.xlsx")
        _save_upload(grupos_usuario, gu_path)
        _save_upload(dados_sistema, ds_path)

        result = executar_mapeamento_acessos(gu_path, ds_path)
        prefer = _to_list_paths(result) + ["resultado_rbac.xlsx", "mapped_access.xlsx", "output.xlsx"]
        out_path = _pick_output_xlsx(prefer, workdir)
        if not out_path:
            raise HTTPException(status_code=500, detail="RBAC: arquivo de saída não foi gerado.")

        beautify_excel(out_path, table_style="TableStyleMedium2")

        cleanup = BackgroundTask(lambda: shutil.rmtree(workdir, ignore_errors=True))
        return FileResponse(
            path=out_path,
            filename=os.path.basename(out_path),
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            background=cleanup,
        )
    except HTTPException:
        shutil.rmtree(workdir, ignore_errors=True)
        raise
    except Exception:
        logger.exception("RBAC falhou")
        shutil.rmtree(workdir, ignore_errors=True)
        raise HTTPException(status_code=500, detail="RBAC falhou. Verifique os dados de entrada.")


# ----- IGA -----
@app.post("/analyze/iga")
def analyze_iga(request: Request, acessos_mapeados: UploadFile = File(...), dados_sistema: UploadFile = File(...)):
    _check_key(request)
    workdir = _mk_workdir()
    try:
        am_path = os.path.join(workdir, "acessos_mapeados.xlsx")
        ds_path = os.path.join(workdir, "dados_sistema.xlsx")
        _save_upload(acessos_mapeados, am_path)
        _save_upload(dados_sistema, ds_path)

        with CHDIR_LOCK:
            prev = os.getcwd()
            os.chdir(workdir)
            try:
                try:
                    result = executar_grupos_uxc(am_path, ds_path)
                except TypeError:
                    result = executar_grupos_uxc(am_path)
            finally:
                os.chdir(prev)

        prefer = _to_list_paths(result) + ["grupos_das_telas_uxc.xlsx", "resultado_iga.xlsx", "output.xlsx"]
        out_path = _pick_output_xlsx(prefer, workdir)
        if not out_path:
            raise HTTPException(status_code=500, detail="IGA: arquivo de saída não encontrado após a execução.")

        removed_count = 0
        try:
            import pandas as pd
            in_rows = len(pd.read_excel(am_path, engine="openpyxl"))
            out_rows = len(pd.read_excel(out_path, engine="openpyxl"))
            if in_rows and out_rows and in_rows > out_rows:
                removed_count = in_rows - out_rows
        except Exception:
            removed_count = 0

        beautify_excel(out_path, table_style="TableStyleMedium2")

        headers = {"X-IGA-Removed": str(removed_count)}
        cleanup = BackgroundTask(lambda: shutil.rmtree(workdir, ignore_errors=True))
        return FileResponse(
            path=out_path,
            filename=os.path.basename(out_path),
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            background=cleanup,
            headers=headers,
        )
    except HTTPException:
        shutil.rmtree(workdir, ignore_errors=True)
        raise
    except Exception:
        logger.exception("IGA falhou")
        shutil.rmtree(workdir, ignore_errors=True)
        raise HTTPException(status_code=500, detail="IGA falhou. Verifique os dados de entrada.")


@app.get("/health")
def health():
    return {"status": "ok"}
