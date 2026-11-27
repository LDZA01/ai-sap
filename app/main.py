from __future__ import annotations

import asyncio
import logging
import shutil
import tempfile
from contextlib import asynccontextmanager
from hashlib import sha256
from hmac import compare_digest
from pathlib import Path
from typing import Literal
from urllib.parse import quote
from uuid import uuid4

from fastapi import FastAPI, File, Form, HTTPException, Query, Request, UploadFile, WebSocket, WebSocketDisconnect
from fastapi.responses import FileResponse, HTMLResponse, Response
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates

from app.bom_reader import load_bom
from app.characteristic_process import read_logon_config
from app.characteristic_reader import load_characteristics
from app.config_reader import read_config
from app.info_record_reader import INFO_RECORD_FORMAT, load_info_records
from app.info_record_flag_reader import INFO_RECORD_FLAG_FORMAT, load_info_record_flags
from app.info_record_flag_actions import FlagActions
from app.input_templates import TEMPLATES, build_logon_template, build_template, template_specs
from app.min_max_stock_reader import MIN_MAX_STOCK_FORMAT, load_min_max_stock
from app.miro.delivery import result_url as miro_result_url
from app.miro.web import register_miro_routes, require_miro_origin
from app.pploadingdate.web import register_pploadingdate_routes
from app.pricing_reader import PRICING_FORMAT, PRICING_FORMATS, load_pricing
from app.sap_profiles import register_sap_profile_routes
from app.task_queue import TaskQueue
from app.task_store import DETAIL_PAGE_SIZE

BASE_DIR = Path(__file__).resolve().parent.parent
FORMATS = {"paper", "vendor", "raw_paper_vendor", "raw_paper_country", "edgeband_vendor", "country_region", "melamine_color", "hpl_color_code", INFO_RECORD_FORMAT, INFO_RECORD_FLAG_FORMAT, MIN_MAX_STOCK_FORMAT}


def _load_update_rows(path, format_name, row_limit=None):
    if format_name == INFO_RECORD_FLAG_FORMAT:
        return load_info_record_flags(path, limit=row_limit)
    if format_name == MIN_MAX_STOCK_FORMAT:
        return load_min_max_stock(path, limit=row_limit)
    if format_name == INFO_RECORD_FORMAT:
        return load_info_records(path, limit=row_limit)
    return load_characteristics(path, limit=row_limit, format_name=format_name)


def _write_upload(upload: UploadFile, destination: Path, *, allow_xlsm=False):
    allowed = {".xlsx", ".xlsm"} if allow_xlsm else {".xlsx"}
    if Path(upload.filename or "").suffix.lower() not in allowed:
        raise ValueError("กรุณาใช้ไฟล์ Excel .xlsx หรือ .xlsm" if allow_xlsm else "กรุณาใช้ไฟล์ Excel .xlsx")
    with destination.open("wb") as output:
        shutil.copyfileobj(upload.file, output, length=1024 * 1024)


def _validate_inputs(kind, config_path, source_path, format_name="paper", row_limit=None):
    if row_limit is not None and row_limit < 1:
        raise ValueError("Row limit ต้องมากกว่า 0")
    if kind == "pricing":
        if format_name not in PRICING_FORMATS:
            raise ValueError("Sales Pricing format ไม่ถูกต้อง")
        read_logon_config(config_path)
        items = load_pricing(source_path, limit=row_limit, format_name=format_name)
        if not items:
            raise ValueError(f"ไม่พบข้อมูล {format_name.upper()} ในไฟล์")
        return len(items)
    if kind == "mm02":
        if format_name not in FORMATS:
            raise ValueError("Update format ไม่ถูกต้อง")
        read_logon_config(config_path)
        items = _load_update_rows(source_path, format_name, row_limit)
        if not items:
            raise ValueError("ไม่พบข้อมูลในไฟล์")
        return len(items)
    read_config(config_path)
    groups, errors = load_bom(source_path)
    if errors:
        raise ValueError("; ".join(errors))
    if not groups:
        raise ValueError("ไม่พบข้อมูล BOM ในไฟล์")
    return len(groups)


def _public_task(task, store=None):
    data = {key: value for key, value in task.items() if key not in {"output_name", "log_name"}}
    data["result_url"] = f"/api/tasks/{task['id']}/download/result" if task["output_name"] else None
    data["log_url"] = f"/api/tasks/{task['id']}/download/log" if task["log_name"] else None
    if task['kind'] == 'miro' and store is not None and (job := store.miro_job(task['id'])):
        if job['result_sha256'] and data['result_url']:
            data['result_url'] = miro_result_url(task['id'], job['share_key'])
        data['teams_status'] = job['delivery_status']
        data['teams_detail'] = job['delivery_detail']
        data['schedule_name'] = job['intent'].get('schedule_name')
    if task['kind'] == 'pploadingdate' and store is not None and (job := store.pploadingdate_job(task['id'])):
        if job['result_sha256'] and job['share_key'] and data['result_url']:
            data['result_url'] = miro_result_url(task['id'], job['share_key'])
        data['teams_status'] = job['delivery_status']
        data['teams_detail'] = job['delivery_detail']
        settings = store.pploadingdate_settings() or {}
        data['teams_configured'] = bool(settings.get('protected_webhook'))
    return data


def create_app(base_dir: Path = BASE_DIR, queue: TaskQueue | None = None):
    service = queue or TaskQueue(base_dir)

    @asynccontextmanager
    async def lifespan(application):
        service.start()
        try:
            yield
        finally:
            await asyncio.to_thread(service.close)

    application = FastAPI(title="SAP Task Queue", lifespan=lifespan)
    application.state.task_queue = service
    application.mount("/static", StaticFiles(directory=BASE_DIR / "static"), name="static")
    templates = Jinja2Templates(directory=BASE_DIR / "templates")
    asset_versions = {
        name: sha256((BASE_DIR / "static" / name).read_bytes()).hexdigest()[:16]
        for name in ("style.css", "tasks.js")
    }
    register_miro_routes(application, service, _public_task)
    register_sap_profile_routes(application, service.store)
    register_pploadingdate_routes(application, service, _public_task)

    @application.get("/", response_class=HTMLResponse)
    async def index(request: Request):
        return templates.TemplateResponse(
            request=request, name="index.html",
            context={"asset_versions": asset_versions, "input_templates": template_specs()},
            headers={"Cache-Control": "no-store", "Referrer-Policy": "no-referrer"},
        )

    @application.get("/api/templates/{format_name}")
    async def download_template(format_name: str):
        if format_name == "logon_config":
            filename = "Template_SAP_Logon_Config.xlsx"
            content = await asyncio.to_thread(build_logon_template)
        else:
            spec = TEMPLATES.get(format_name)
            if spec is None:
                raise HTTPException(404, "ไม่พบ Template สำหรับประเภทนี้")
            filename = spec.filename
            content = await asyncio.to_thread(build_template, format_name)
        return Response(
            content=content,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f'attachment; filename="{filename}"'},
        )

    def prepare_task(kind, config_file, source_file, format_name, row_limit, flag_complete="on", flag_purchasing_org="on"):
        actions = FlagActions(flag_complete, flag_purchasing_org) if format_name == INFO_RECORD_FLAG_FORMAT else None
        task_id = uuid4().hex
        directory = service.task_dir(task_id)
        directory.mkdir(parents=True)
        try:
            _write_upload(config_file, directory / "config.xlsx")
            _write_upload(source_file, directory / "source.xlsx", allow_xlsm=kind == "pricing")
            total = _validate_inputs(kind, directory / "config.xlsx", directory / "source.xlsx", format_name, row_limit)
            arguments = (task_id, kind, format_name, Path(source_file.filename or "data.xlsx").name[:256], row_limit, total)
            return service.enqueue(*arguments, flag_actions=actions) if actions is not None else service.enqueue(*arguments)
        except Exception:
            # This directory was just created for an upload that was never queued.
            if service.store.get(task_id) is None and directory.exists():
                shutil.rmtree(directory)
            raise

    async def enqueue(kind, config_file, source_file, format_name, row_limit, flag_complete="on", flag_purchasing_org="on"):
        try:
            task = await asyncio.to_thread(prepare_task, kind, config_file, source_file, format_name, row_limit,
                                          flag_complete, flag_purchasing_org)
            return {"task": _public_task(task), "job_id": task["id"]}
        except ValueError as exc:
            raise HTTPException(422, str(exc)) from exc

    @application.post("/api/tasks/mm02", status_code=201)
    @application.post("/characteristic/upload", status_code=201)
    @application.post("/characteristic/run", status_code=201)
    async def add_mm02(
        config_file: UploadFile = File(...), characteristic_file: UploadFile = File(...),
        format_name: str = Form("paper"), row_limit: int | None = Form(None),
        flag_complete: str = Form("on"), flag_purchasing_org: str = Form("on"),
    ):
        return await enqueue("mm02", config_file, characteristic_file, format_name, row_limit,
                             flag_complete, flag_purchasing_org)

    @application.post("/api/tasks/bom", status_code=201)
    @application.post("/run", status_code=201)
    async def add_bom(config_file: UploadFile = File(...), bom_file: UploadFile = File(...)):
        return await enqueue("bom", config_file, bom_file, "bom", None)

    @application.post("/api/tasks/pricing", status_code=201)
    async def add_pricing(config_file: UploadFile = File(...), pricing_file: UploadFile = File(...),
                          format_name: str = Form(PRICING_FORMAT), row_limit: int | None = Form(None)):
        return await enqueue("pricing", config_file, pricing_file, format_name, row_limit)

    async def validate_upload(kind, config_file, source_file, format_name, row_limit,
                              flag_complete="on", flag_purchasing_org="on"):
        preview_root = service.root / "previews"
        preview_root.mkdir(parents=True, exist_ok=True)
        def validate():
            if format_name == INFO_RECORD_FLAG_FORMAT:
                FlagActions(flag_complete, flag_purchasing_org)
            with tempfile.TemporaryDirectory(dir=preview_root) as temporary:
                directory = Path(temporary)
                _write_upload(config_file, directory / "config.xlsx")
                _write_upload(source_file, directory / "source.xlsx", allow_xlsm=kind == "pricing")
                return _validate_inputs(kind, directory / "config.xlsx", directory / "source.xlsx", format_name, row_limit)
        try:
            total = await asyncio.to_thread(validate)
            return {"ok": True, "total": total, "errors": []}
        except Exception as exc:
            return {"ok": False, "errors": [str(exc)]}

    @application.post("/characteristic/validate")
    async def validate_mm02(
        config_file: UploadFile = File(...), characteristic_file: UploadFile = File(...),
        format_name: str = Form("paper"), row_limit: int | None = Form(None),
        flag_complete: str = Form("on"), flag_purchasing_org: str = Form("on"),
    ):
        return await validate_upload("mm02", config_file, characteristic_file, format_name, row_limit,
                                     flag_complete, flag_purchasing_org)

    @application.post("/validate")
    async def validate_bom(config_file: UploadFile = File(...), bom_file: UploadFile = File(...)):
        return await validate_upload("bom", config_file, bom_file, "bom", None)

    @application.post("/pricing/validate")
    async def validate_pricing(config_file: UploadFile = File(...), pricing_file: UploadFile = File(...),
                               format_name: str = Form(PRICING_FORMAT), row_limit: int | None = Form(None)):
        return await validate_upload("pricing", config_file, pricing_file, format_name, row_limit)

    @application.post("/characteristic/count")
    async def count_mm02(characteristic_file: UploadFile = File(...), format_name: str = Form("paper")):
        preview_root = service.root / "previews"
        preview_root.mkdir(parents=True, exist_ok=True)
        def count():
            if format_name not in FORMATS:
                raise ValueError("Update format ไม่ถูกต้อง")
            with tempfile.TemporaryDirectory(dir=preview_root) as temporary:
                path = Path(temporary) / "source.xlsx"
                _write_upload(characteristic_file, path)
                return len(_load_update_rows(path, format_name))
        try:
            return {"count": await asyncio.to_thread(count)}
        except Exception as exc:
            raise HTTPException(422, str(exc)) from exc

    @application.get("/api/tasks")
    async def tasks(kind: Literal["mm02", "bom", "pricing", "miro", "pploadingdate"] = "mm02", before: int | None = None,
                    limit: int = Query(20, ge=1, le=100)):
        snapshot = await asyncio.to_thread(service.store.snapshot, kind, before, limit)
        snapshot["tasks"] = [_public_task(task, service.store) for task in snapshot["tasks"]]
        snapshot["deleted_ids"] = list(service.deleted_ids)
        return snapshot

    def require_task(task_id):
        task = service.store.get(task_id)
        if task is None:
            raise HTTPException(404, "ไม่พบ task")
        return task

    @application.get("/api/tasks/{task_id}")
    async def task(task_id: str):
        return _public_task(require_task(task_id), service.store)

    @application.get("/api/tasks/{task_id}/rows")
    async def rows(task_id: str, before: int | None = Query(None, ge=1),
                   after: int | None = Query(None, ge=1),
                   limit: int = Query(DETAIL_PAGE_SIZE, ge=1, le=DETAIL_PAGE_SIZE)):
        task = require_task(task_id)
        if before is not None and after is not None:
            raise HTTPException(422, "กรุณาระบุ before หรือ after อย่างใดอย่างหนึ่ง")
        def load_page():
            page = service.store.row_page(task_id, before, after, limit)
            if task["format_name"] == INFO_RECORD_FLAG_FORMAT and any(
                not row["info_record"] for row in page["rows"]
            ):
                # Older history stored only Material; recover identifiers from its own input.
                try:
                    items = load_info_record_flags(service.task_dir(task_id) / "source.xlsx", limit=task["row_limit"])
                except Exception:
                    logging.getLogger(__name__).warning("Could not recover Info Rec. for task %s", task_id, exc_info=True)
                else:
                    service.store.backfill_info_records(task_id, items)
                    page = service.store.row_page(task_id, before, after, limit)
            return page

        return await asyncio.to_thread(load_page)

    @application.post("/api/tasks/{task_id}/stop")
    async def stop(task_id: str, request: Request):
        if require_task(task_id)['kind'] in {'miro', 'pploadingdate'}:
            require_miro_origin(request)
        return {"task": _public_task(await asyncio.to_thread(service.stop, task_id), service.store)}

    @application.post("/characteristic/stop")
    async def stop_legacy(request: Request, job_id: str = Form(...)):
        return await stop(job_id, request)

    @application.delete("/api/tasks/{task_id}")
    async def delete(task_id: str, request: Request):
        if require_task(task_id)['kind'] in {'miro', 'pploadingdate'}:
            require_miro_origin(request)
        try:
            await asyncio.to_thread(service.delete, task_id)
        except PermissionError as exc:
            filename = Path(exc.filename).name if exc.filename else "ไฟล์ของงานนี้"
            raise HTTPException(
                409,
                f"ลบงานไม่ได้: {filename} กำลังถูกใช้งานหรือไม่มีสิทธิ์ลบ "
                "กรุณาปิดไฟล์ใน Excel/โปรแกรมอื่น แล้วลองลบอีกครั้ง",
            ) from exc
        except ValueError as exc:
            raise HTTPException(409, str(exc)) from exc
        return {"ok": True}

    @application.post("/api/queue/{action}")
    async def control_queue(action: Literal["pause", "resume"]):
        await asyncio.to_thread(service.pause, action == "pause")
        return {"ok": True}

    @application.get("/api/tasks/{task_id}/download/{artifact}")
    async def download_task(task_id: str, artifact: Literal["result", "log"], key: str | None = None):
        task = require_task(task_id)
        name = task["output_name" if artifact == "result" else "log_name"]
        if not name:
            raise HTTPException(404, "ยังไม่มีไฟล์ผล")
        directory = service.task_dir(task_id)
        path = (directory / name).resolve()
        if not path.is_relative_to(directory) or not path.is_file():
            raise HTTPException(404, "ไม่พบไฟล์ผล")
        if task['kind'] == 'miro' and artifact == 'result':
            job = service.store.miro_job(task_id)
            if key is not None and not (job and job['result_sha256'] and key.isascii()
                                        and compare_digest(job['share_key'], key)):
                raise HTTPException(403, 'ลิงก์ดาวน์โหลด MIRO ไม่ถูกต้อง')
            if job and job['result_sha256']:
                content = await asyncio.to_thread(path.read_bytes)
                if sha256(content).hexdigest() != job['result_sha256']:
                    raise HTTPException(409, 'ไฟล์ผล MIRO เปลี่ยนหลังจากบันทึกงาน')
                return Response(content, media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                                headers={'Content-Disposition': 'attachment; filename="STOInvoice.xlsx"',
                                         'Cache-Control': 'no-store', 'Referrer-Policy': 'no-referrer'})
        if task['kind'] == 'pploadingdate' and artifact == 'result' and key is not None:
            job = service.store.pploadingdate_job(task_id)
            if not (job and job['result_sha256'] and job['share_key'] and key.isascii()
                    and compare_digest(job['share_key'], key)):
                raise HTTPException(403, 'ลิงก์ดาวน์โหลด PP Loading Date ไม่ถูกต้อง')
            content = await asyncio.to_thread(path.read_bytes)
            if sha256(content).hexdigest() != job['result_sha256']:
                raise HTTPException(409, 'ไฟล์ผล PP Loading Date เปลี่ยนหลังจากบันทึกงาน')
            filename = f"{Path(task['filename']).stem[:120]}_result.xlsx"
            return Response(content, media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                            headers={'Content-Disposition': f"attachment; filename*=UTF-8''{quote(filename, safe='')}",
                                     'Cache-Control': 'no-store', 'Referrer-Policy': 'no-referrer'})
        filename = f"{Path(task['filename']).stem[:120]}_{task_id[:8]}_result.xlsx" if artifact == "result" else f"task_{task_id[:8]}.log"
        return FileResponse(path, filename=filename)

    @application.get("/download/{file_name}")
    async def download_legacy(file_name: str):
        directory = (base_dir / "outputs").resolve()
        path = (directory / file_name).resolve()
        if path.parent != directory or not path.is_file():
            raise HTTPException(404, "ไม่พบไฟล์")
        return FileResponse(path, filename=path.name)

    @application.get("/examples/{file_name}")
    async def examples(file_name: str):
        directory = (BASE_DIR / "examples").resolve()
        path = (directory / file_name).resolve()
        if path.parent != directory or not path.is_file():
            raise HTTPException(404, "ไม่พบ template")
        return FileResponse(path, filename=path.name)

    @application.websocket("/ws/tasks")
    async def events(websocket: WebSocket):
        await websocket.accept()
        last_version = -1
        try:
            while True:
                version = service.version
                if version != last_version:
                    await websocket.send_json({"type": "changed", "version": version})
                    last_version = version
                try:
                    await asyncio.wait_for(websocket.receive_text(), timeout=1)
                except asyncio.TimeoutError:
                    pass
        except (WebSocketDisconnect, RuntimeError):
            pass

    return application


app = create_app()
