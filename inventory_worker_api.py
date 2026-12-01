from datetime import date, datetime, timedelta
from pathlib import Path
import hashlib
import importlib.util
import json
import math
import os
import re
import shutil
import threading
import time
import uuid
from typing import Any

from fastapi import FastAPI, HTTPException
from fastapi.responses import FileResponse
from pydantic import BaseModel
from openpyxl import load_workbook

ROOT = Path(os.environ.get("INVENTORY_DATA_DIR", "/inventory")).resolve()
LOG_PATH = ROOT / "Logs" / "execution_log.jsonl"
_LOG_LOCK = threading.Lock()
_IN_FLIGHT: dict[str, float] = {}
SCRIPT = Path("/app/inventory_cost_analyzer.py")
if not SCRIPT.exists():
    SCRIPT = ROOT / "inventory_cost_analyzer.py"
spec = importlib.util.spec_from_file_location("inventory_analysis", SCRIPT)
if spec is None or spec.loader is None:
    raise RuntimeError(f"無法載入分析程式：{SCRIPT}")
analysis = importlib.util.module_from_spec(spec)
spec.loader.exec_module(analysis)

app = FastAPI(title="Inventory Cost Analysis", docs_url=None, redoc_url=None)


def _safe_path(relative_path: str) -> Path:
    candidate = Path(relative_path)
    if (
        candidate.is_absolute()
        or not candidate.parts
        or candidate.parts[0] != "Input"
        or "\\" in relative_path
        or "\x00" in relative_path
        or any(part in {"..", ""} for part in candidate.parts)
    ):
        raise ValueError("檔案路徑格式不安全。")
    path = (ROOT / candidate).resolve()
    if path == ROOT or ROOT not in path.parents:
        raise ValueError("檔案路徑必須位於共用資料夾內。")
    return path


def _safe_dir(name: str) -> Path:
    if name not in {"Input", "Report", "Archive", "Quarantine", "Demo", "Logs"}:
        raise ValueError("資料夾名稱不在允許清單內。")
    path = ROOT / name
    path.mkdir(parents=True, exist_ok=True)
    resolved = path.resolve()
    if resolved == ROOT or ROOT not in resolved.parents:
        raise ValueError("資料夾路徑必須位於共用資料根目錄內。")
    return resolved


def _safe_log_file() -> Path:
    log_dir = _safe_dir("Logs")
    path = log_dir / "execution_log.jsonl"
    resolved = path.resolve()
    if resolved.parent != log_dir:
        raise ValueError("歷程檔路徑不安全。")
    return resolved


def _safe_managed_file(directory: str, name: str) -> Path:
    if directory not in {"Input", "Report", "Archive"} or not name or Path(name).name != name:
        raise ValueError("續跑檔案識別格式不合法。")
    path = (_safe_dir(directory) / name).resolve()
    if path.parent != _safe_dir(directory):
        raise ValueError("續跑檔案路徑超出允許目錄。")
    return path


def _append_log(record: dict[str, Any]) -> None:
    log_path = _safe_log_file()
    safe = {key: _json_value(value) for key, value in record.items()}
    with _LOG_LOCK, log_path.open("a", encoding="utf-8") as stream:
        stream.write(json.dumps(safe, ensure_ascii=False, separators=(",", ":")) + "\n")


def _fingerprint(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def _successful_fingerprints() -> set[str]:
    log_path = _safe_log_file()
    if not log_path.is_file():
        return set()
    found: set[str] = set()
    with _LOG_LOCK, log_path.open("r", encoding="utf-8") as stream:
        for line in stream:
            try:
                row = json.loads(line)
            except json.JSONDecodeError:
                continue
            if row.get("status") in {"success", "notified"} and row.get("fingerprint"):
                found.add(row["fingerprint"])
    return found


def _claim_fingerprint(fingerprint: str) -> bool:
    now = time.time()
    with _LOG_LOCK:
        expired = [key for key, claimed_at in _IN_FLIGHT.items() if now - claimed_at > 4 * 60 * 60]
        for key in expired:
            _IN_FLIGHT.pop(key, None)
        if fingerprint in _IN_FLIGHT:
            return False
        _IN_FLIGHT[fingerprint] = now
        return True


def _release_fingerprint(fingerprint: str | None) -> None:
    if fingerprint:
        with _LOG_LOCK:
            _IN_FLIGHT.pop(fingerprint, None)


def _input_demo_prefixes() -> tuple[str, ...]:
    raw = os.getenv("DEMO_FILE_PREFIXES", "DEMO_,示意_,範例_")
    return tuple(value.strip().casefold() for value in raw.split(",") if value.strip())


def _workbook_rejection_reason(path: Path) -> str | None:
    """Return a safe reason when an xlsx is not an analyzable inventory workbook."""
    try:
        workbook = load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return "Excel 檔案無法讀取。"
    try:
        sheets = set(workbook.sheetnames)
        required_sheets = {"進貨資料表", "盤點資料表", "POS銷售資料"}
        if not required_sheets.issubset(sheets):
            return "缺少必要盤點工作表。"

        def headers(sheet_name: str, row_number: int = 1) -> list[str]:
            row = next(workbook[sheet_name].iter_rows(
                min_row=row_number, max_row=row_number, values_only=True
            ), ())
            return [str(value).strip() if value is not None else "" for value in row]

        contracts = {
            "進貨資料表": {"品號", "收貨數"},
            "盤點資料表": {"品號", "盤點日期", "庫存數量"},
        }
        for sheet_name, required in contracts.items():
            if not required.issubset(set(headers(sheet_name))):
                return "盤點工作表欄位不符合分析契約。"

        pos_headers = headers("POS銷售資料", row_number=2)
        if len(pos_headers) < 7 or pos_headers[0] != "POS品號" or pos_headers[2] != "POS品名" or pos_headers[6] != "銷售數量":
            return "POS 銷售工作表欄位不符合分析契約。"

        mapping_sheet = "POS商品對應表" if "POS商品對應表" in sheets else "BOM 配方表"
        if mapping_sheet not in sheets:
            return "缺少 POS 商品對應工作表。"
        if not {"POS品號", "ERP品號", "每份標準用量"}.issubset(set(headers(mapping_sheet))):
            return "POS 商品對應工作表欄位不符合分析契約。"
        return None
    except Exception:
        return "Excel 工作表結構無法驗證。"
    finally:
        workbook.close()


def _collision_safe_target(directory: Path, filename: str) -> Path:
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    target = directory / f"{stamp}__{Path(filename).name}"
    counter = 1
    while target.exists():
        target = directory / f"{stamp}_{counter}__{Path(filename).name}"
        counter += 1
    resolved = target.resolve()
    if resolved.parent != directory.resolve():
        raise ValueError("隔離目標路徑超出允許目錄。")
    return resolved


def _move_source_with_copy_fallback(source: Path, destination: Path) -> bool:
    """Move an uploaded workbook; return True when a verified copy must remain in Input."""
    try:
        shutil.move(str(source), str(destination))
        return False
    except OSError:
        # Cloud-synced Windows bind mounts can reject unlink/rename after copy2
        # has already created the destination. Accept only a byte-identical copy.
        if not destination.is_file():
            raise
        if not source.is_file():
            return False
        if _fingerprint(source) != _fingerprint(destination):
            raise ValueError("歸檔副本驗證失敗。")
        return True


def _safe_error(exc: Exception) -> str:
    message = str(exc)
    message = re.sub(r"(?i)(bearer\s+)[^\s,;]+", r"\1[REDACTED]", message)
    message = re.sub(r"(?i)(api[_-]?key|authorization|password|token)(\s*[:=]\s*)[^\s,;]+", r"\1\2[REDACTED]", message)
    return message[:300]


def _json_value(value: Any) -> Any:
    if isinstance(value, (date, datetime)):
        return value.isoformat()[:10]
    if isinstance(value, float) and not math.isfinite(value):
        return None
    return value


def _variance_cost_rank(row: dict[str, Any]) -> float:
    try:
        value = float(row.get("差異成本") or 0)
        return abs(value) if math.isfinite(value) else -1
    except (TypeError, ValueError):
        return -1


def _read_report_summary(report_path: Path) -> dict[str, Any]:
    workbook = load_workbook(report_path, read_only=True, data_only=True)
    try:
        if not {"分析摘要", "品項差異明細", "待修正資料"}.issubset(workbook.sheetnames):
            raise ValueError("分析報表缺少必要工作表。")

        summary_rows = list(workbook["分析摘要"].iter_rows(values_only=True))
        if not summary_rows or len(summary_rows[0]) < 2:
            raise ValueError("分析摘要工作表沒有可讀取的欄位。")
        summary_table = {
            str(row[0]): _json_value(row[1])
            for row in summary_rows[1:]
            if row and row[0] is not None
        }

        details = workbook["品項差異明細"].iter_rows(values_only=True)
        headers = [str(value) for value in next(details)]
        detail_rows = [dict(zip(headers, row)) for row in details]
        ranked = sorted(
            detail_rows,
            key=_variance_cost_rank,
            reverse=True,
        )[:5]
        exception_sheet = workbook["待修正資料"].iter_rows(values_only=True)
        exception_headers = [str(value) for value in next(exception_sheet, ())]
        exception_rows = [dict(zip(exception_headers, row)) for row in exception_sheet]
        dq_warnings = []
        if "資料品質檢核" in workbook.sheetnames:
            dq_sheet = workbook["資料品質檢核"].iter_rows(values_only=True)
            dq_headers = [str(value) for value in next(dq_sheet, ())]
            for row in dq_sheet:
                item = dict(zip(dq_headers, row))
                if any(value is not None and str(value).strip() for value in item.values()):
                    dq_warnings.append({"type": item.get("類型"), "row": item.get("列號"), "sku": item.get("SKU"), "reason": item.get("原因")})

        def number(label: str) -> float:
            value = summary_table.get(label)
            if value is None:
                raise ValueError(f"分析摘要缺少欄位：{label}")
            return float(value)

        required = ["期初盤點日", "期末盤點日", "品項數", "短少品項", "溢餘品項", "差異成本淨額", "絕對差異成本"]
        missing = [label for label in required if label not in summary_table]
        if missing:
            raise ValueError("分析摘要缺少欄位：" + ", ".join(missing))

        top5 = []
        for row in ranked:
            top5.append({
                "item_code": row.get("ERP品號"),
                "item_name": row.get("品名"),
                "variance_qty": _json_value(row.get("差異量")),
                "variance_cost": _json_value(row.get("差異成本")),
                "status": row.get("差異狀態"),
            })

        return {
            "period_start": summary_table["期初盤點日"],
            "period_end": summary_table["期末盤點日"],
            "item_count": int(number("品項數")),
            "shortage_count": int(number("短少品項")),
            "surplus_count": int(number("溢餘品項")),
            "net_variance_cost": number("差異成本淨額"),
            "absolute_variance_cost": number("絕對差異成本"),
            "top5": top5,
            "data_quality": {
                "passed": True, "blocking_errors": [], "warnings": dq_warnings,
                "valid_rows_count": int(summary_table.get("資料品質有效列數") or 0),
                "excluded_rows_count": int(summary_table.get("資料品質排除列數") or 0),
            },
            "data_quality_warnings": [
                {"type": row.get("類型"), "code": row.get("代碼"), "description": row.get("說明")}
                for row in exception_rows
                if any(value is not None and str(value).strip() for value in row.values())
            ],
        }
    finally:
        workbook.close()


class ArchiveRequest(BaseModel):
    input_file: str
    report_name: str
    run_id: str | None = None
    execution_id: str | None = None
    started_at: str | None = None
    app_mode: str = "test"
    fingerprint: str | None = None
    summary: dict[str, Any] | None = None


class DQQuarantineRequest(BaseModel):
    input_file: str
    run_id: str
    execution_id: str | None = None
    app_mode: str = "test"
    fingerprint: str | None = None


def _read_log_records() -> list[dict[str, Any]]:
    log_path = _safe_log_file()
    if not log_path.is_file():
        return []
    records = []
    with _LOG_LOCK, log_path.open("r", encoding="utf-8") as stream:
        for line in stream:
            try:
                row = json.loads(line)
                if isinstance(row, dict):
                    records.append(row)
            except json.JSONDecodeError:
                continue
    return records


def _stage_context(record: dict[str, Any]) -> dict[str, Any]:
    return {key: record.get(key) for key in (
        "run_id", "execution_id", "started_at", "app_mode", "input_file",
        "fingerprint", "report_name", "report_path", "archive_path", "summary",
        "risk_level", "risk_reason", "subject", "email_html", "ai_fallback",
    ) if key in record}


def _latest_stage_by_run(records: list[dict[str, Any]]) -> tuple[dict[str, dict[str, Any]], dict[str, dict[str, Any]]]:
    latest: dict[str, dict[str, Any]] = {}
    checkpoints: dict[str, dict[str, Any]] = {}
    for record in records:
        run_id = record.get("run_id")
        if not isinstance(run_id, str):
            continue
        latest[run_id] = record
        if record.get("event_type") == "stage" and record.get("stage") in {"analyzed", "archived", "summarized", "notified"}:
            checkpoints[run_id] = record
    return latest, checkpoints


@app.get("/health")
def health():
    return {"status": "ok", "data_root": str(ROOT), "script": str(SCRIPT)}


@app.post("/scan")
def scan_inputs():
    input_dir = _safe_dir("Input")
    quarantine_dir = _safe_dir("Quarantine")
    demo_dir = _safe_dir("Demo")
    files = []
    quarantined = []
    demonstrations = []
    skipped_duplicates = []
    ignored = []
    observed_count = 0
    completed_fingerprints = _successful_fingerprints()
    for path in input_dir.iterdir():
        if not path.is_file():
            continue
        lower = path.name.lower()
        if path.name.startswith("~$") or path.name.startswith(".") or lower in {"thumbs.db", "desktop.ini"}:
            ignored.append(path.name)
            continue
        observed_count += 1
        if path.suffix.lower() == ".xlsx":
            if any(path.name.casefold().startswith(prefix) for prefix in _input_demo_prefixes()):
                target = _collision_safe_target(demo_dir, path.name)
                shutil.move(str(path), str(target))
                relative_target = target.relative_to(ROOT).as_posix()
                demonstrations.append({"name": path.name, "demo_path": relative_target})
                now = datetime.now().astimezone().isoformat()
                _append_log({"run_id": f"demo_{uuid.uuid4().hex[:8]}", "started_at": now, "finished_at": now, "duration_ms": 0, "app_mode": os.getenv("APP_MODE", "test"), "input_file": f"Input/{path.name}", "report_name": None, "risk_level": None, "status": "skipped_demo", "failed_node": None, "error_message": None, "demo_path": relative_target})
                continue
            rejection_reason = _workbook_rejection_reason(path)
            if rejection_reason:
                target = _collision_safe_target(quarantine_dir, path.name)
                shutil.move(str(path), str(target))
                relative_source = f"Input/{path.name}"
                relative_target = target.relative_to(ROOT).as_posix()
                quarantined.append({"name": path.name, "archive_name": target.name, "reason": rejection_reason})
                now = datetime.now().astimezone().isoformat()
                _append_log({"run_id": f"quarantine_{uuid.uuid4().hex[:8]}", "started_at": now, "finished_at": now, "duration_ms": 0, "app_mode": os.getenv("APP_MODE", "test"), "input_file": relative_source, "report_name": None, "risk_level": None, "status": "quarantined", "failed_node": "Input classification", "error_message": rejection_reason, "quarantine_path": relative_target})
                continue
            fingerprint = _fingerprint(path)
            if fingerprint in completed_fingerprints:
                relative_source = f"Input/{path.name}"
                skipped_duplicates.append({"name": path.name, "fingerprint": fingerprint})
                if not any(row.get("status") == "skipped_duplicate" and row.get("fingerprint") == fingerprint for row in _read_log_records()):
                    now = datetime.now().astimezone().isoformat()
                    _append_log({"run_id": f"run_{datetime.now():%Y%m%d%H%M%S}_{uuid.uuid4().hex[:8]}", "started_at": now, "finished_at": now, "duration_ms": 0, "app_mode": os.getenv("APP_MODE", "test"), "input_file": relative_source, "report_name": None, "risk_level": None, "status": "skipped_duplicate", "failed_node": None, "error_message": None, "fingerprint": fingerprint})
                continue
            files.append(path)
            continue
        # Move every other visible file to a collision-safe quarantine name.
        target = _collision_safe_target(quarantine_dir, path.name)
        source_rel = path.relative_to(ROOT).as_posix()
        shutil.move(str(path), str(target))
        quarantined.append({"name": path.name, "archive_name": target.name, "reason": "僅接受符合盤點工作簿格式的 .xlsx 檔案。"})
        _append_log({"run_id": f"quarantine_{uuid.uuid4().hex[:8]}", "started_at": datetime.now().astimezone().isoformat(), "finished_at": datetime.now().astimezone().isoformat(), "duration_ms": 0, "app_mode": os.getenv("APP_MODE", "test"), "input_file": source_rel, "report_name": None, "risk_level": None, "status": "quarantined", "failed_node": None, "error_message": "僅接受符合盤點工作簿格式的 .xlsx 檔案。", "quarantine_path": str(target.relative_to(ROOT).as_posix())})
    files.sort(key=lambda path: (path.stat().st_mtime_ns, path.name.casefold()))
    return {
        "status": "success",
        "observed_count": observed_count,
        "files": [
            {
                "name": path.name,
                "path": f"/inventory/Input/{path.name}",
                "relative_input": f"Input/{path.name}",
                "size": path.stat().st_size,
                "modified_ns": path.stat().st_mtime_ns,
            }
            for path in files
        ],
        "quarantined": quarantined,
        "demonstrations": demonstrations,
        "skipped_duplicates": skipped_duplicates,
        "ignored_count": len(ignored),
    }


@app.get("/inputs")
def list_inputs():
    input_dir = _safe_dir("Input")
    files = [
        path for path in input_dir.iterdir()
        if path.is_file() and path.suffix.lower() == ".xlsx"
        and not path.name.startswith(("~$", "."))
    ]
    files.sort(key=lambda path: (path.stat().st_mtime_ns, path.name.casefold()))
    return {
        "status": "success",
        "files": [
            {"name": path.name, "path": f"/inventory/Input/{path.name}",
             "relative_input": f"Input/{path.name}", "size": path.stat().st_size,
             "modified_ns": path.stat().st_mtime_ns}
            for path in files
        ],
    }


@app.post("/runs/no-file")
def log_no_file(payload: dict[str, Any] | None = None):
    observed_count = int((payload or {}).get("observed_count") or 0)
    if observed_count > 0:
        return {"status": "classified_only", "message": "本輪已完成檔案分類，沒有可計算的盤點檔。"}
    now = datetime.now().astimezone().isoformat()
    run_id = f"run_{datetime.now():%Y%m%d%H%M%S}_{uuid.uuid4().hex[:8]}"
    _append_log({"run_id": run_id, "started_at": now, "finished_at": now, "duration_ms": 0, "app_mode": os.getenv("APP_MODE", "test"), "input_file": None, "report_name": None, "risk_level": None, "status": "no_file", "failed_node": None, "error_message": None})
    return {"status": "no_file", "run_id": run_id, "message": "目前無待處理盤點檔。"}


@app.post("/runs/dq-blocked/quarantine")
def quarantine_dq_blocked(request: DQQuarantineRequest):
    if not re.fullmatch(r"run_[A-Za-z0-9_-]{1,80}", request.run_id) or request.app_mode not in {"test", "prod"}:
        raise HTTPException(status_code=400, detail="執行識別或模式設定不合法。")
    try:
        source = _safe_path(request.input_file)
        if not source.is_file():
            raise FileNotFoundError
        target = _collision_safe_target(_safe_dir("Quarantine"), source.name)
        shutil.move(str(source), str(target))
        now = datetime.now().astimezone().isoformat()
        relative_source = request.input_file
        relative_target = target.relative_to(ROOT).as_posix()
        _append_log({
            "run_id": request.run_id, "execution_id": request.execution_id,
            "started_at": now, "finished_at": now, "duration_ms": 0,
            "app_mode": request.app_mode, "input_file": relative_source,
            "report_name": None, "risk_level": None, "status": "dq_blocked",
            "failed_node": "Data Quality Validation", "error_message": "資料品質檢核阻斷成本分析。",
            "fingerprint": request.fingerprint, "quarantine_path": relative_target,
        })
        return {"status": "dq_blocked", "input_file": relative_source, "quarantine_path": relative_target, "message": "資料品質檢核未通過；檔案已隔離，未產出成本報表。"}
    except FileNotFoundError as exc:
        raise HTTPException(status_code=404, detail="待隔離的盤點檔不存在。") from exc
    except Exception as exc:
        raise HTTPException(status_code=400, detail=_safe_error(exc)) from exc


@app.post("/runs/finalize")
def finalize_run(payload: dict[str, Any]):
    allowed = {"success", "notified", "skipped_duplicate", "failed"}
    status = payload.get("status")
    if status not in allowed:
        raise HTTPException(status_code=400, detail="執行狀態不合法。")
    record = {key: payload.get(key) for key in ("run_id", "started_at", "finished_at", "duration_ms", "app_mode", "input_file", "report_name", "risk_level", "risk_reason", "status", "failed_node", "error_message", "fingerprint")}
    if record.get("error_message") is not None:
        record["error_message"] = _safe_error(Exception(str(record["error_message"])))
    _append_log(record)
    _release_fingerprint(record.get("fingerprint"))
    return {"status": "success"}


@app.post("/runs/bind")
def bind_execution(payload: dict[str, Any]):
    run_id = str(payload.get("run_id") or "")
    execution_id = str(payload.get("execution_id") or "")
    if not re.fullmatch(r"run_[A-Za-z0-9_-]{1,80}", run_id) or not re.fullmatch(r"[A-Za-z0-9_-]{1,100}", execution_id):
        raise HTTPException(status_code=400, detail="執行識別格式不合法。")
    _append_log({"event_type": "binding", "run_id": run_id, "execution_id": execution_id, "status": "running", "started_at": datetime.now().astimezone().isoformat()})
    return {"status": "success", "run_id": run_id}


@app.post("/runs/stage")
def record_stage(payload: dict[str, Any]):
    run_id = str(payload.get("run_id") or "")
    stage = str(payload.get("stage") or "")
    if not re.fullmatch(r"run_[A-Za-z0-9_-]{1,80}", run_id):
        raise HTTPException(status_code=400, detail="run_id 格式不合法。")
    if stage not in {"analyzed", "archived", "summarized", "notified"}:
        raise HTTPException(status_code=400, detail="執行階段不合法。")
    execution_id = str(payload.get("execution_id") or "")
    if execution_id and not re.fullmatch(r"[A-Za-z0-9_-]{1,100}", execution_id):
        raise HTTPException(status_code=400, detail="execution_id 格式不合法。")
    app_mode = str(payload.get("app_mode") or "test").lower()
    if app_mode not in {"test", "prod"}:
        raise HTTPException(status_code=400, detail="APP_MODE 設定不合法。")
    record = {
        "event_type": "stage", "run_id": run_id, "execution_id": execution_id,
        "started_at": str(payload.get("started_at") or datetime.now().astimezone().isoformat()),
        "finished_at": datetime.now().astimezone().isoformat(),
        "duration_ms": payload.get("duration_ms"), "app_mode": app_mode,
        "input_file": payload.get("input_file"), "fingerprint": payload.get("fingerprint"),
        "stage": stage, "status": stage, "report_name": payload.get("report_name"),
        "report_path": payload.get("report_path"), "archive_path": payload.get("archive_path"),
        "summary": payload.get("summary"), "risk_level": payload.get("risk_level"),
        "risk_reason": payload.get("risk_reason"), "subject": payload.get("subject"),
        "email_html": payload.get("email_html"), "ai_fallback": bool(payload.get("ai_fallback", False)),
        "failed_node": None, "error_message": None,
    }
    if stage in {"analyzed", "archived", "summarized", "notified"}:
        if not record["report_name"] or not re.fullmatch(r"庫存差異分析報表_\d{8}_\d{6}\.xlsx", str(record["report_name"])):
            raise HTTPException(status_code=400, detail="報表名稱格式不合法。")
        if not isinstance(record["summary"], dict):
            raise HTTPException(status_code=400, detail="摘要資料格式不合法。")
        if stage == "analyzed" and not str(record["report_path"] or "").startswith("/inventory/Input/"):
            raise HTTPException(status_code=400, detail="分析報表路徑不在 Input 目錄。")
        if stage in {"archived", "summarized", "notified"}:
            if not str(record["report_path"] or "").startswith("/inventory/Report/"):
                raise HTTPException(status_code=400, detail="歸檔報表路徑不在 Report 目錄。")
            if not str(record["archive_path"] or "").startswith("/inventory/Archive/"):
                raise HTTPException(status_code=400, detail="來源封存路徑不在 Archive 目錄。")
        if stage in {"summarized", "notified"}:
            if not isinstance(record["subject"], str) or len(record["subject"]) > 300:
                raise HTTPException(status_code=400, detail="信件主旨缺漏或過長。")
            if not isinstance(record["email_html"], str) or len(record["email_html"]) > 100_000:
                raise HTTPException(status_code=400, detail="信件內容缺漏或過長。")
    if record["input_file"] is not None and not re.fullmatch(r"(?:Input|Archive)/[^/\\]{1,255}", str(record["input_file"])):
        raise HTTPException(status_code=400, detail="來源檔識別格式不合法。")
    _append_log(record)
    if stage == "notified":
        _release_fingerprint(record.get("fingerprint"))
    return {"status": "success", "run_id": run_id, "stage": stage}


@app.get("/runs/resumable")
def get_resumable_run():
    records = _read_log_records()
    latest, checkpoints = _latest_stage_by_run(records)
    for run_id, terminal in reversed(list(latest.items())):
        if terminal.get("status") != "failed":
            continue
        checkpoint = checkpoints.get(run_id)
        stage = checkpoint.get("stage") if checkpoint else None
        if stage not in {"analyzed", "archived", "summarized"}:
            continue
        context = _stage_context(checkpoint)
        if stage == "analyzed":
            resume_from = "archived"
            if not str(context.get("report_path") or "").startswith("/inventory/Input/"):
                continue
            if not re.fullmatch(r"庫存差異分析報表_\d{8}_\d{6}\.xlsx", str(context.get("report_name") or "")):
                continue
            if not _safe_managed_file("Input", str(context["report_name"])).is_file():
                continue
            try:
                if not _safe_path(str(context.get("input_file") or "")).is_file():
                    continue
            except ValueError:
                continue
        elif stage == "archived":
            resume_from = "summarized"
            if not str(context.get("report_path") or "").startswith("/inventory/Report/"):
                continue
            if not re.fullmatch(r"庫存差異分析報表_\d{8}_\d{6}\.xlsx", str(context.get("report_name") or "")):
                continue
            if not _safe_managed_file("Report", str(context["report_name"])).is_file():
                continue
            archive_name = Path(str(context.get("archive_path") or "")).name
            if not archive_name or not _safe_managed_file("Archive", archive_name).is_file():
                continue
        else:
            resume_from = "notified"
            if not context.get("email_html") or not context.get("subject"):
                continue
            if not _safe_managed_file("Report", str(context.get("report_name") or "")).is_file():
                continue
            archive_name = Path(str(context.get("archive_path") or "")).name
            if not archive_name or not _safe_managed_file("Archive", archive_name).is_file():
                continue
        return {"status": "resume_available", "resume_from": resume_from, "last_completed_stage": stage, "context": context}
    return {"status": "none", "message": "目前沒有可續跑的失敗執行。"}


@app.post("/runs/failure")
def record_failure(payload: dict[str, Any]):
    execution_id = str(payload.get("execution_id") or "")
    if execution_id and not re.fullmatch(r"[A-Za-z0-9_-]{1,100}", execution_id):
        raise HTTPException(status_code=400, detail="execution_id 格式不合法。")
    records = _read_log_records()
    mapped = [r for r in records if execution_id and str(r.get("execution_id") or "") == execution_id]
    run_id = str(mapped[-1].get("run_id")) if mapped else str(payload.get("run_id") or f"run_{execution_id or uuid.uuid4().hex[:8]}")
    latest, checkpoints = _latest_stage_by_run(records)
    previous = latest.get(run_id, {})
    checkpoint = checkpoints.get(run_id, {})
    if previous.get("status") == "failed" and previous.get("execution_id") == execution_id:
        return {"status": "already_recorded", "run_id": run_id, "last_completed_stage": previous.get("last_completed_stage") or checkpoint.get("stage"), "failed_node": previous.get("failed_node"), "error_message": previous.get("error_message")}
    error = str(payload.get("error_message") or "未提供錯誤訊息")
    record = {
        **_stage_context(checkpoint), "event_type": "failure", "run_id": run_id,
        "execution_id": execution_id, "started_at": previous.get("started_at") or checkpoint.get("started_at") or payload.get("started_at"),
        "finished_at": datetime.now().astimezone().isoformat(),
        "duration_ms": payload.get("duration_ms"), "app_mode": payload.get("app_mode") or previous.get("app_mode") or "test",
        "status": "failed", "last_completed_stage": checkpoint.get("stage"),
        "failed_node": str(payload.get("failed_node") or "未提供")[:120],
        "error_message": _safe_error(Exception(error)),
    }
    _append_log(record)
    return {"status": "success", "run_id": run_id, "last_completed_stage": record["last_completed_stage"], "failed_node": record["failed_node"], "error_message": record["error_message"]}


@app.get("/runs/summary")
def summarize_runs(days: int = 7, start: str | None = None, end: str | None = None):
    if days < 1 or days > 365:
        raise HTTPException(status_code=400, detail="days 僅接受 1 至 365。")
    now = datetime.now().astimezone()
    try:
        start_dt = datetime.fromisoformat(start).astimezone() if start else now - timedelta(days=days)
        end_dt = datetime.fromisoformat(end).astimezone() if end else now
    except ValueError as exc:
        raise HTTPException(status_code=400, detail="start/end 必須是 ISO 8601 日期時間。") from exc
    if end_dt <= start_dt:
        raise HTTPException(status_code=400, detail="end 必須晚於 start。")
    records = _read_log_records()
    latest, checkpoints = _latest_stage_by_run(records)
    in_range = []
    for run_id, row in latest.items():
        stamp = row.get("finished_at") or row.get("started_at")
        try:
            dt = datetime.fromisoformat(str(stamp)).astimezone()
        except (TypeError, ValueError):
            continue
        if start_dt <= dt <= end_dt:
            in_range.append((run_id, row, checkpoints.get(run_id, {})))
    status_of = lambda row: "notified" if row.get("status") == "success" else row.get("status")
    counts = {key: sum(1 for _, row, _ in in_range if status_of(row) == key) for key in ("notified", "failed", "skipped_duplicate", "no_file", "quarantined", "skipped_demo")}
    total = sum(1 for _, row, _ in in_range if status_of(row) not in {"quarantined", "skipped_demo"}) + counts["skipped_demo"]
    denominator = counts["notified"] + counts["failed"]
    durations = [(row.get("finished_at") or row.get("started_at"), row.get("duration_ms")) for _, row, _ in in_range if status_of(row) in {"notified", "success", "failed"} and isinstance(row.get("duration_ms"), (int, float))]
    durations = [(stamp, float(value)) for stamp, value in durations]
    average = sum(value for _, value in durations) / len(durations) if durations else None
    maximum = max((value for _, value in durations), default=None)
    recent = max(durations, key=lambda pair: str(pair[0]))[1] if durations else None
    net_total = absolute_total = 0.0
    summary_count = missing_summary_count = 0
    risk_counts = {"🟢 正常": 0, "🟡 留意": 0, "🔴 高風險": 0}
    for _, row, checkpoint in in_range:
        summary = row.get("summary") or checkpoint.get("summary") or {}
        # Backward-compatible recovery for older successful logs that saved report_name but no summary snapshot.
        if not summary and re.fullmatch(r"庫存差異分析報表_\d{8}_\d{6}\.xlsx", str(row.get("report_name") or "")):
            try:
                legacy_report = _safe_managed_file("Report", str(row["report_name"]))
                if legacy_report.is_file():
                    summary = _read_report_summary(legacy_report)
            except (OSError, ValueError):
                summary = {}
        if isinstance(summary, dict) and isinstance(summary.get("net_variance_cost"), (int, float)) and isinstance(summary.get("absolute_variance_cost"), (int, float)):
            net_total += float(summary["net_variance_cost"])
            absolute_total += float(summary["absolute_variance_cost"])
            summary_count += 1
        elif status_of(row) in {"notified", "success"} or checkpoint.get("stage") in {"analyzed", "archived", "summarized", "notified"}:
            missing_summary_count += 1
        risk_level = row.get("risk_level") or checkpoint.get("risk_level")
        if risk_level in risk_counts:
            risk_counts[risk_level] += 1
    result = {
        "period_start": start_dt.isoformat(), "period_end": end_dt.isoformat(), "total_executions": total,
        "notified": counts["notified"], "failed": counts["failed"], "success_rate_percent": round(counts["notified"] / denominator * 100, 2) if denominator else None,
        "skipped_duplicate": counts["skipped_duplicate"], "no_file": counts["no_file"], "quarantined": counts["quarantined"], "skipped_demo": counts["skipped_demo"],
        "duration_ms": {"average": round(average, 2) if average is not None else None, "maximum": maximum, "most_recent": recent},
        "variance_cost": {"unit_note": "金額單位沿用 Python 報表『差異成本』欄位；目前未在系統設定幣別。", "net_total": net_total, "absolute_total": absolute_total, "summarized_runs": summary_count, "legacy_or_missing_summary_runs": missing_summary_count},
        "risk_distribution": risk_counts,
    }
    md = [f"# 盤點營運週報（{result['period_start'][:10]} 至 {result['period_end'][:10]}）", "", f"- 總執行：{total}", f"- 成功通知：{counts['notified']}", f"- 失敗：{counts['failed']}", f"- 成功率（成功通知 / 成功通知 + 失敗）：{result['success_rate_percent'] if result['success_rate_percent'] is not None else 'N/A'}%", f"- 略過重複：{counts['skipped_duplicate']}；示意檔略過：{counts['skipped_demo']}；無檔案：{counts['no_file']}；隔離：{counts['quarantined']}", f"- 耗時 ms（平均 / 最大 / 最近）：{result['duration_ms']['average']} / {maximum} / {recent}", f"- 累計淨差異成本：{net_total}；累計絕對差異成本：{absolute_total}", f"- 風險分佈：正常 {risk_counts['🟢 正常']}、留意 {risk_counts['🟡 留意']}、高風險 {risk_counts['🔴 高風險']}", "- 金額單位沿用 Python 報表欄位；缺少摘要的舊紀錄不納入成本累計。"]
    result["markdown"] = "\n".join(md)
    result["html"] = "<h2>盤點營運週報</h2><pre>" + result["markdown"].replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;") + "</pre>"
    return result


@app.post("/run")
def run_analysis(input_file: str | None = None, run_id: str | None = None, app_mode: str | None = None, execution_id: str | None = None):
    started_at = datetime.now().astimezone()
    run_id = run_id or f"run_{datetime.now():%Y%m%d%H%M%S}_{uuid.uuid4().hex[:8]}"
    app_mode = (app_mode or os.getenv("APP_MODE", "test")).lower()
    if not re.fullmatch(r"run_[A-Za-z0-9_-]{1,80}", run_id) or app_mode not in {"test", "prod"}:
        raise HTTPException(status_code=400, detail="執行識別或模式設定不合法。")
    source_relative = None
    fingerprint = None
    try:
        if not input_file:
            raise ValueError("缺少 input_file 相對路徑。")
        source = _safe_path(input_file)
        if source.suffix.lower() != ".xlsx" or source.name.startswith("~$"):
            raise ValueError("只接受非暫存的 .xlsx 檔案。")
        if not source.is_file():
            raise FileNotFoundError(f"找不到輸入檔：{source}")

        source_relative = str(source.relative_to(ROOT)).replace("\\", "/")
        fingerprint = _fingerprint(source)
        if fingerprint in _successful_fingerprints():
            finished_at = datetime.now().astimezone()
            _append_log({"run_id": run_id, "execution_id": execution_id, "started_at": started_at.isoformat(), "finished_at": finished_at.isoformat(), "duration_ms": int((finished_at-started_at).total_seconds()*1000), "app_mode": app_mode, "input_file": source_relative, "report_name": None, "risk_level": None, "status": "skipped_duplicate", "failed_node": None, "error_message": None, "fingerprint": fingerprint})
            return {"status": "skipped_duplicate", "input_file": source_relative, "fingerprint": fingerprint}
        if not _claim_fingerprint(fingerprint):
            finished_at = datetime.now().astimezone()
            _append_log({"run_id": run_id, "execution_id": execution_id, "started_at": started_at.isoformat(), "finished_at": finished_at.isoformat(), "duration_ms": int((finished_at-started_at).total_seconds()*1000), "app_mode": app_mode, "input_file": source_relative, "report_name": None, "risk_level": None, "status": "skipped_duplicate", "failed_node": None, "error_message": None, "fingerprint": fingerprint})
            return {"status": "skipped_duplicate", "input_file": source_relative, "fingerprint": fingerprint}
        _append_log({"run_id": run_id, "execution_id": execution_id, "started_at": started_at.isoformat(), "finished_at": None, "duration_ms": None, "app_mode": app_mode, "input_file": source_relative, "report_name": None, "risk_level": None, "status": "started", "failed_node": None, "error_message": None, "fingerprint": fingerprint})

        try:
            analysis_result = analysis.run(source, return_result=True)
        except analysis.DataQualityBlocked as exc:
            finished_at = datetime.now().astimezone()
            dq = exc.report
            _release_fingerprint(fingerprint)
            safe_error = "資料品質檢核阻斷成本分析。"
            _append_log({"run_id": run_id, "execution_id": execution_id, "started_at": started_at.isoformat(), "finished_at": finished_at.isoformat(), "duration_ms": int((finished_at-started_at).total_seconds()*1000), "app_mode": app_mode, "input_file": source_relative, "report_name": None, "risk_level": None, "status": "dq_blocked", "failed_node": "Data Quality Validation", "error_message": safe_error, "fingerprint": fingerprint, "data_quality": dq})
            return {"status": "dq_blocked", "input_file": source_relative, "fingerprint": fingerprint, "data_quality": dq, "error_message": safe_error}
        report = Path(analysis_result["report_path"]).resolve()
        if ROOT not in report.parents or not report.is_file():
            raise ValueError("Python 回傳的報表不存在於共用資料夾。")
        return {
            "status": "success",
            "input_file": source_relative,
            "report": report.name,
            "container_path": str(report),
            "summary": _read_report_summary(report),
            "data_quality": analysis_result["data_quality"],
            "fingerprint": fingerprint,
        }
    except Exception as exc:
        _release_fingerprint(fingerprint)
        finished_at = datetime.now().astimezone()
        _append_log({"run_id": run_id, "execution_id": execution_id, "started_at": started_at.isoformat(), "finished_at": finished_at.isoformat(), "duration_ms": int((finished_at-started_at).total_seconds()*1000), "app_mode": app_mode, "input_file": source_relative, "report_name": None, "risk_level": None, "status": "failed", "failed_node": "執行 Python 盤點差異分析", "error_message": _safe_error(exc), "fingerprint": fingerprint})
        raise HTTPException(status_code=400, detail=_safe_error(exc)) from exc


@app.get("/download/{report_name}")
def download_report(report_name: str):
    if not re.fullmatch(r"庫存差異分析報表_\d{8}_\d{6}\.xlsx", report_name):
        raise HTTPException(status_code=400, detail="報表檔名格式不正確。")
    report = (_safe_dir("Report") / report_name).resolve()
    if ROOT not in report.parents or not report.is_file():
        raise HTTPException(status_code=404, detail="找不到指定報表。")
    return FileResponse(
        report,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=report_name,
    )


@app.post("/archive")
def archive_files(request: ArchiveRequest):
    try:
        if request.run_id and not re.fullmatch(r"run_[A-Za-z0-9_-]{1,80}", request.run_id):
            raise ValueError("run_id 格式不合法。")
        if request.execution_id and not re.fullmatch(r"[A-Za-z0-9_-]{1,100}", request.execution_id):
            raise ValueError("execution_id 格式不合法。")
        if request.app_mode not in {"test", "prod"}:
            raise ValueError("APP_MODE 設定不合法。")
        source = _safe_path(request.input_file)
        report_name = Path(request.report_name).name
        if report_name != request.report_name or not re.fullmatch(
            r"庫存差異分析報表_\d{8}_\d{6}\.xlsx", report_name
        ):
            raise ValueError("報表檔名格式不正確。")
        report = _safe_path(f"Input/{report_name}")
        if not source.is_file() or not report.is_file():
            raise FileNotFoundError("來源檔或分析報表不存在，無法歸檔。")

        report_dir = _safe_dir("Report")
        archive_dir = _safe_dir("Archive")
        final_report = report_dir / report_name
        if final_report.exists():
            raise FileExistsError(f"報表已存在，為避免覆蓋而停止：{final_report.name}")
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        archived_source = archive_dir / f"{stamp}__{source.name}"
        counter = 1
        while archived_source.exists():
            archived_source = archive_dir / f"{stamp}_{counter}__{source.name}"
            counter += 1

        moved_report = moved_source = False
        source_cleanup_pending = False
        try:
            shutil.move(str(report), str(final_report))
            moved_report = True
            source_cleanup_pending = _move_source_with_copy_fallback(source, archived_source)
            moved_source = True
            if request.run_id and request.summary:
                _append_log({
                    "event_type": "stage", "run_id": request.run_id,
                    "execution_id": request.execution_id, "started_at": request.started_at,
                    "finished_at": datetime.now().astimezone().isoformat(), "app_mode": request.app_mode,
                    "input_file": f"Archive/{archived_source.name}", "fingerprint": request.fingerprint,
                    "stage": "archived", "status": "archived", "report_name": final_report.name,
                    "report_path": str(final_report), "archive_path": str(archived_source),
                    "summary": request.summary, "risk_level": None, "risk_reason": None,
                    "source_cleanup_pending": source_cleanup_pending,
                })
        except Exception:
            if moved_source and archived_source.exists() and not source.exists():
                shutil.move(str(archived_source), str(source))
            if moved_report and final_report.exists() and not report.exists():
                shutil.move(str(final_report), str(report))
            raise

        return {
            "status": "success",
            "report_name": final_report.name,
            "report_path": str(final_report),
            "archive_name": archived_source.name,
            "archive_path": str(archived_source),
            "source_cleanup_pending": source_cleanup_pending,
        }
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc

