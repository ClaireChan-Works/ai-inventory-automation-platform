from datetime import date, datetime
from pathlib import Path
import importlib.util
import math
import os
import re
import shutil
from typing import Any

from fastapi import FastAPI, HTTPException
from fastapi.responses import FileResponse
from pydantic import BaseModel
from openpyxl import load_workbook

ROOT = Path(os.environ.get("INVENTORY_DATA_DIR", "/inventory")).resolve()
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
    path = (ROOT / relative_path).resolve()
    if ROOT not in path.parents:
        raise ValueError("檔案路徑必須位於共用資料夾內。")
    return path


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
        }
    finally:
        workbook.close()


class ArchiveRequest(BaseModel):
    input_file: str
    report_name: str


@app.get("/health")
def health():
    return {"status": "ok", "data_root": str(ROOT), "script": str(SCRIPT)}


@app.get("/inputs")
def list_inputs():
    input_dir = ROOT / "Input"
    input_dir.mkdir(parents=True, exist_ok=True)
    files = [
        path for path in input_dir.iterdir()
        if path.is_file() and path.suffix.lower() == ".xlsx" and not path.name.startswith("~$")
    ]
    files.sort(key=lambda path: (path.stat().st_mtime_ns, path.name.casefold()))
    return {
        "status": "success",
        "input_dir": str(input_dir),
        "files": [
            {
                "name": path.name,
                "path": f"/inventory/Input/{path.name}",
                "relative_input": f"Input/{path.name}",
            }
            for path in files
        ],
    }


@app.post("/run")
def run_analysis(input_file: str | None = None):
    try:
        if not input_file:
            raise ValueError("缺少 input_file 相對路徑。")
        source = _safe_path(input_file)
        if source.suffix.lower() != ".xlsx" or source.name.startswith("~$"):
            raise ValueError("只接受非暫存的 .xlsx 檔案。")
        if not source.is_file():
            raise FileNotFoundError(f"找不到輸入檔：{source}")

        report = Path(analysis.run(source)).resolve()
        if ROOT not in report.parents or not report.is_file():
            raise ValueError("Python 回傳的報表不存在於共用資料夾。")
        return {
            "status": "success",
            "input_file": str(source.relative_to(ROOT)).replace("\\", "/"),
            "report": report.name,
            "container_path": str(report),
            "summary": _read_report_summary(report),
        }
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc


@app.get("/download/{report_name}")
def download_report(report_name: str):
    if not re.fullmatch(r"庫存差異分析報表_\d{8}_\d{6}\.xlsx", report_name):
        raise HTTPException(status_code=400, detail="報表檔名格式不正確。")
    report = (ROOT / "Report" / report_name).resolve()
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
        source = _safe_path(request.input_file)
        report_name = Path(request.report_name).name
        if report_name != request.report_name or not re.fullmatch(
            r"庫存差異分析報表_\d{8}_\d{6}\.xlsx", report_name
        ):
            raise ValueError("報表檔名格式不正確。")
        report = _safe_path(f"Input/{report_name}")
        if not source.is_file() or not report.is_file():
            raise FileNotFoundError("來源檔或分析報表不存在，無法歸檔。")

        report_dir = ROOT / "Report"
        archive_dir = ROOT / "Archive"
        report_dir.mkdir(parents=True, exist_ok=True)
        archive_dir.mkdir(parents=True, exist_ok=True)
        final_report = report_dir / report_name
        if final_report.exists():
            raise FileExistsError(f"報表已存在，為避免覆蓋而停止：{final_report.name}")
        archived_source = archive_dir / f"{datetime.now():%Y%m%d_%H%M%S}__{source.name}"

        shutil.move(str(report), str(final_report))
        try:
            shutil.move(str(source), str(archived_source))
        except Exception:
            shutil.move(str(final_report), str(report))
            raise

        return {
            "status": "success",
            "report_name": final_report.name,
            "report_path": str(final_report),
            "archive_name": archived_source.name,
            "archive_path": str(archived_source),
        }
    except Exception as exc:
        raise HTTPException(status_code=400, detail=str(exc)) from exc

