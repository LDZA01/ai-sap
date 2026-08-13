from __future__ import annotations

import asyncio
import threading
from pathlib import Path
from uuid import uuid4

from fastapi import FastAPI, File, Form, Request, UploadFile, WebSocket, WebSocketDisconnect
from fastapi.responses import FileResponse, HTMLResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates

from app.characteristic_process import run_characteristic_process, validate_characteristic_files
from app.characteristic_reader import load_characteristics
from app.runner import run_process, validate_files


BASE_DIR = Path(__file__).resolve().parent.parent
UPLOAD_DIR = BASE_DIR / "uploads"
OUTPUT_DIR = BASE_DIR / "outputs"

# ── MM02 concurrency guard ────────────────────────────────────────────────────
# SAP GUI scripting uses a single session on this VM — only one MM02 job
# may run at a time. Upload endpoint rejects with HTTP 409 if lock is held.
_mm02_lock = asyncio.Lock()
_mm02_stop_event = threading.Event()
_mm02_jobs: dict[str, dict] = {}   # job_id → {config_path, characteristic_path, …}
_status_connections: set[WebSocket] = set()   # browsers watching the status banner
# ─────────────────────────────────────────────────────────────────────────────

app = FastAPI(title="SAP BOM Upload")
app.mount("/static", StaticFiles(directory=BASE_DIR / "static"), name="static")
templates = Jinja2Templates(directory=BASE_DIR / "templates")


def _save_upload(upload: UploadFile, prefix: str) -> Path:
    UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
    suffix = Path(upload.filename or "").suffix or ".xlsx"
    path = UPLOAD_DIR / f"{prefix}_{uuid4().hex}{suffix}"
    with path.open("wb") as file:
        file.write(upload.file.read())
    return path


@app.get("/", response_class=HTMLResponse)
async def index(request: Request):
    return templates.TemplateResponse("index.html", {"request": request})


@app.post("/validate", response_class=HTMLResponse)
async def validate(request: Request, config_file: UploadFile = File(...), bom_file: UploadFile = File(...)):
    config_path = _save_upload(config_file, "config")
    bom_path = _save_upload(bom_file, "bom")
    errors = validate_files(config_path, bom_path)
    return templates.TemplateResponse(
        "index.html",
        {
            "request": request,
            "validation_errors": errors,
            "validation_ok": not errors,
        },
    )


@app.post("/run", response_class=HTMLResponse)
async def run(request: Request, config_file: UploadFile = File(...), bom_file: UploadFile = File(...)):
    config_path = _save_upload(config_file, "config")
    bom_path = _save_upload(bom_file, "bom")
    errors = validate_files(config_path, bom_path)
    if errors:
        return templates.TemplateResponse(
            "index.html",
            {"request": request, "validation_errors": errors, "validation_ok": False},
        )

    try:
        result = run_process(config_path, bom_path, BASE_DIR)
        return templates.TemplateResponse(
            "index.html",
            {
                "request": request,
                "result": result,
                "download_name": result.output_path.name,
                "log_name": result.log_path.name,
            },
        )
    except Exception as exc:
        return templates.TemplateResponse(
            "index.html",
            {"request": request, "run_error": str(exc)},
            status_code=500,
        )


@app.post("/characteristic/validate")
async def validate_characteristic(
    request: Request,
    format_name: str = Form("paper"),
    row_limit: int | None = Form(None),
    config_file: UploadFile = File(...),
    characteristic_file: UploadFile = File(...),
):
    config_path = _save_upload(config_file, "config")
    characteristic_path = _save_upload(characteristic_file, "characteristic")
    errors = validate_characteristic_files(
        config_path,
        characteristic_path,
        format_name=format_name,
        row_limit=row_limit,
    )
    if "application/json" in request.headers.get("accept", "") or request.headers.get("x-requested-with") == "XMLHttpRequest":
        return JSONResponse({"ok": not errors, "errors": errors})

    return templates.TemplateResponse(
        "index.html",
        {
            "request": request,
            "characteristic_validation_errors": errors,
            "characteristic_validation_ok": not errors,
            "characteristic_format": format_name,
            "characteristic_row_limit": row_limit,
        },
    )


@app.post("/characteristic/run", response_class=HTMLResponse)
async def run_characteristic(
    request: Request,
    format_name: str = Form("paper"),
    row_limit: int = Form(5),
    config_file: UploadFile = File(...),
    characteristic_file: UploadFile = File(...),
):
    config_path = _save_upload(config_file, "config")
    characteristic_path = _save_upload(characteristic_file, "characteristic")
    errors = validate_characteristic_files(
        config_path,
        characteristic_path,
        format_name=format_name,
        row_limit=row_limit,
    )
    if errors:
        return templates.TemplateResponse(
            "index.html",
            {
                "request": request,
                "characteristic_validation_errors": errors,
                "characteristic_validation_ok": False,
                "characteristic_format": format_name,
                "characteristic_row_limit": row_limit,
            },
        )

    try:
        CHARACTERISTIC_STOP_EVENT.clear()
        result = await asyncio.to_thread(
            run_characteristic_process,
            config_path,
            characteristic_path,
            BASE_DIR,
            format_name,
            CHARACTERISTIC_STOP_EVENT,
            row_limit,
        )
        return templates.TemplateResponse(
            "index.html",
            {
                "request": request,
                "characteristic_result": result,
                "characteristic_download_name": result.output_path.name,
                "characteristic_log_name": result.log_path.name,
                "characteristic_format": format_name,
                "characteristic_row_limit": row_limit,
            },
        )
    except Exception as exc:
        return templates.TemplateResponse(
            "index.html",
            {
                "request": request,
                "characteristic_run_error": str(exc),
                "characteristic_format": format_name,
                "characteristic_row_limit": row_limit,
            },
            status_code=500,
        )


@app.post("/characteristic/stop", response_class=HTMLResponse)
async def stop_characteristic(request: Request):
    _mm02_stop_event.set()
    return templates.TemplateResponse(
        "index.html",
        {
            "request": request,
            "characteristic_stop_notice": "Stop requested. MM02 will stop after the current material finishes.",
        },
    )


@app.get("/download/{file_name}")
async def download(file_name: str):
    path = OUTPUT_DIR / file_name
    return FileResponse(path, filename=file_name)


@app.get("/examples/{file_name}")
async def examples(file_name: str):
    path = BASE_DIR / "examples" / file_name
    return FileResponse(path, filename=file_name)


@app.get("/mm02/status")
async def mm02_status():
    """Poll this endpoint to check if an MM02 job is currently running."""
    return {"running": _mm02_lock.locked()}


@app.post("/characteristic/count")
async def count_characteristic_rows(
    characteristic_file: UploadFile = File(...),
    format_name: str = Form("paper"),
):
    """Count available data rows in an uploaded characteristic Excel file."""
    tmp_path = _save_upload(characteristic_file, "characteristic_preview")
    try:
        items = load_characteristics(tmp_path, limit=None, format_name=format_name)
        return {"count": len(items)}
    except Exception as exc:
        return JSONResponse(status_code=422, content={"error": str(exc)})
    finally:
        try:
            tmp_path.unlink(missing_ok=True)
        except Exception:
            pass


# ── MM02 WebSocket endpoints ───────────────────────────────────────────────────


async def _broadcast_mm02_status(running: bool) -> None:
    """Push running-state change to every connected status watcher."""
    dead: set[WebSocket] = set()
    for ws in list(_status_connections):
        try:
            await ws.send_json({"running": running})
        except Exception:
            dead.add(ws)
    _status_connections.difference_update(dead)


@app.websocket("/ws/mm02/status")
async def ws_mm02_status(websocket: WebSocket):
    """Push-based MM02 status channel. Replaces polling.

    Sends {running: bool} immediately on connect, then again whenever
    the MM02 job starts or finishes.
    Keeps the connection alive with a heartbeat every 30 s.
    """
    await websocket.accept()
    _status_connections.add(websocket)
    try:
        await websocket.send_json({"running": _mm02_lock.locked()})
        while True:
            try:
                # Wait for a client message (or disconnect). Re-send status as heartbeat.
                await asyncio.wait_for(websocket.receive_text(), timeout=30.0)
            except asyncio.TimeoutError:
                await websocket.send_json({"running": _mm02_lock.locked()})
    except (WebSocketDisconnect, Exception):
        pass
    finally:
        _status_connections.discard(websocket)


@app.post("/characteristic/upload")
async def upload_characteristic(
    format_name: str = Form("paper"),
    row_limit: int | None = Form(None),
    config_file: UploadFile = File(...),
    characteristic_file: UploadFile = File(...),
):
    """Phase-1: validate files and create a job_id. Returns HTTP 409 if a job is already running."""
    if _mm02_lock.locked():
        return JSONResponse(
            status_code=409,
            content={"detail": "มี MM02 กำลังรันอยู่ กรุณารอจนเสร็จหรือกด Stop แล้วลองใหม่"},
        )
    config_path = _save_upload(config_file, "config")
    characteristic_path = _save_upload(characteristic_file, "characteristic")
    errors = validate_characteristic_files(
        config_path, characteristic_path,
        format_name=format_name, row_limit=row_limit,
    )
    if errors:
        return JSONResponse(status_code=422, content={"errors": errors})
    job_id = uuid4().hex
    _mm02_jobs[job_id] = {
        "config_path": config_path,
        "characteristic_path": characteristic_path,
        "format_name": format_name,
        "row_limit": row_limit,
    }
    return {"job_id": job_id}


@app.websocket("/ws/mm02/{job_id}")
async def ws_mm02(websocket: WebSocket, job_id: str):
    """Phase-2: stream MM02 progress over WebSocket.

    Messages sent to client:
      {type: 'start',    total, format}
      {type: 'progress', row, material, status, success, error, skipped}
      {type: 'done',     success_count, error_count, skipped_count, download_name, log_name}
      {type: 'error',    message}

    Messages received from client:
      'stop'  — request graceful stop after current row
    """
    await websocket.accept()

    job = _mm02_jobs.get(job_id)
    if not job:
        await websocket.send_json({"type": "error", "message": "Job not found or expired"})
        await websocket.close()
        return

    if _mm02_lock.locked():
        await websocket.send_json({"type": "error", "message": "มี MM02 กำลังรันอยู่"})
        await websocket.close()
        return

    loop = asyncio.get_running_loop()
    ws_alive = True

    def safe_send(data: dict) -> None:
        """Thread-safe fire-and-forget send to the WebSocket."""
        if ws_alive:
            try:
                asyncio.run_coroutine_threadsafe(websocket.send_json(data), loop)
            except Exception:
                pass

    result = None
    exc_caught = None

    async with _mm02_lock:
        _mm02_stop_event.clear()
        await _broadcast_mm02_status(True)   # ← notify all status watchers

        process_task = asyncio.create_task(
            asyncio.to_thread(
                run_characteristic_process,
                job["config_path"],
                job["characteristic_path"],
                BASE_DIR,
                job["format_name"],
                _mm02_stop_event,
                job["row_limit"],
                safe_send,
            )
        )

        # Listen for client messages while process runs in the background thread.
        while not process_task.done():
            try:
                text = await asyncio.wait_for(websocket.receive_text(), timeout=1.0)
                if text == "stop":
                    _mm02_stop_event.set()
            except asyncio.TimeoutError:
                continue
            except (WebSocketDisconnect, Exception):
                ws_alive = False
                break

        # Always wait for the process to finish (protects SAP from mid-session abort).
        try:
            result = await process_task
        except Exception as exc:
            exc_caught = exc

        _mm02_jobs.pop(job_id, None)
    # ── lock released here ──
    await _broadcast_mm02_status(False)      # ← notify all status watchers

    if not ws_alive:
        return

    if exc_caught is not None:
        try:
            await websocket.send_json({"type": "error", "message": str(exc_caught)})
        except Exception:
            pass
    elif result is not None:
        try:
            await websocket.send_json({
                "type": "done",
                "success_count": result.success_count,
                "error_count": result.error_count,
                "skipped_count": result.skipped_count,
                "download_name": result.output_path.name,
                "log_name": result.log_path.name,
            })
        except Exception:
            pass

    try:
        await websocket.close()
    except Exception:
        pass
