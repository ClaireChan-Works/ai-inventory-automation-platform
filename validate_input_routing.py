"""Isolated routing and data-quality smoke tests for the inventory worker."""
from __future__ import annotations

import json
import os
import shutil
import sys
import tempfile
import types
from pathlib import Path


PROJECT_ROOT = Path(__file__).resolve().parent
TEMP_ROOT = Path(tempfile.gettempdir()).resolve()
IMAGE_FIXTURE_ROOT = Path("/app/test_fixtures")
FIXTURE_ROOT = IMAGE_FIXTURE_ROOT if IMAGE_FIXTURE_ROOT.is_dir() else PROJECT_ROOT / "測試資料" / "工作流分流測試"
os.environ["INVENTORY_DATA_DIR"] = str(PROJECT_ROOT)
os.environ["INVENTORY_MASTER_FILE"] = ""
os.environ["DQ_DUPLICATE_SKU_POLICY"] = "block"

# The desktop Python bundle may not include FastAPI/Pydantic. Stub only the
# route registration surfaces so the real worker functions can be exercised.
fastapi = types.ModuleType("fastapi")


class _App:
    def __init__(self, **_kwargs):
        pass

    def get(self, *_args, **_kwargs):
        return lambda fn: fn

    post = get


class _HTTPException(Exception):
    def __init__(self, status_code=500, detail=None):
        super().__init__(detail)
        self.status_code = status_code
        self.detail = detail


fastapi.FastAPI = _App
fastapi.HTTPException = _HTTPException
responses = types.ModuleType("fastapi.responses")
responses.FileResponse = object
sys.modules["fastapi"] = fastapi
sys.modules["fastapi.responses"] = responses
pydantic = types.ModuleType("pydantic")
pydantic.BaseModel = object
sys.modules["pydantic"] = pydantic

import inventory_worker_api as worker  # noqa: E402


def _fixture(name: str) -> Path:
    path = FIXTURE_ROOT / name
    if not path.is_file():
        raise FileNotFoundError(f"測試檔不存在：{name}")
    return path


def _scan_case(files: list[tuple[Path, str]]) -> tuple[dict, list[dict], Path]:
    root = _new_temp_root(".routing-validation-scan-")
    worker.ROOT = root
    for source, target_name in files:
        shutil.copy2(source, root / "Input" / target_name)
    result = worker.scan_inputs()
    records = worker._read_log_records()
    return result, records, root


def _cleanup(root: Path) -> None:
    resolved = root.resolve()
    if resolved.parent != TEMP_ROOT or not resolved.name.startswith("routing-validation-"):
        raise RuntimeError("測試暫存目錄邊界驗證失敗。")
    shutil.rmtree(resolved)


def _new_temp_root(prefix: str) -> Path:
    root = Path(tempfile.mkdtemp(prefix=prefix.lstrip("."), dir=TEMP_ROOT))
    for folder in ("Input", "Quarantine", "Demo", "Logs"):
        (root / folder).mkdir()
    return root


def main() -> None:
    results: list[dict] = []

    root = _new_temp_root(".routing-validation-analysis-")
    try:
        worker.ROOT = root
        warning_source = _fixture("可計算_資料品質警告.xlsx")
        warning_input = root / "Input" / warning_source.name
        shutil.copy2(warning_source, warning_input)
        warning_result = worker.analysis.run(warning_input, return_result=True)
        warning_dq = warning_result["data_quality"]
        assert warning_dq["passed"] is True
        assert warning_dq["warnings"]
        assert warning_result["report_path"].is_file()
        results.append({"case": "warning_workbook", "status": "success", "report_created": True,
                        "warning_count": len(warning_dq["warnings"])})
    finally:
        _cleanup(root)

    root = _new_temp_root(".routing-validation-blocked-")
    try:
        worker.ROOT = root
        blocked_source = _fixture("DQ_重複SKU阻斷.xlsx")
        blocked_input = root / "Input" / blocked_source.name
        shutil.copy2(blocked_source, blocked_input)
        blocked_result = worker.run_analysis(
            input_file=f"Input/{blocked_input.name}", run_id="run_routing_dq_blocked",
            app_mode="test", execution_id="routing-test",
        )
        assert blocked_result["status"] == "dq_blocked"
        quarantine_result = worker.quarantine_dq_blocked(types.SimpleNamespace(
            input_file=blocked_result["input_file"], run_id="run_routing_dq_blocked",
            execution_id="routing-test", app_mode="test", fingerprint=blocked_result["fingerprint"],
        ))
        assert quarantine_result["status"] == "dq_blocked"
        assert not blocked_input.exists() and Path(root / quarantine_result["quarantine_path"]).is_file()
        assert not list((root / "Input").glob("庫存差異分析報表_*.xlsx"))
        assert worker._read_log_records()[-1]["status"] == "dq_blocked"
        results.append({"case": "duplicate_sku", "status": "dq_blocked", "quarantined": True,
                        "report_created": False})
    finally:
        _cleanup(root)

    cases = [
        ("demo_workbook", [(_fixture("DEMO_示意資料.xlsx"), "DEMO_示意資料.xlsx")], "demonstrations"),
        ("invalid_xlsx", [(_fixture("格式不符_缺必要工作表.xlsx"), "格式不符_缺必要工作表.xlsx")], "quarantined"),
        ("misplaced_text", [(_fixture("錯放_純文字說明.txt"), "錯放_純文字說明.txt")], "quarantined"),
        ("calculable_workbook", [(warning_source, "可計算_資料品質警告.xlsx")], "files"),
    ]
    for case_name, files, result_key in cases:
        response, records, temp_root = _scan_case(files)
        try:
            assert len(response[result_key]) == 1, f"{case_name}: 預期 1 筆 {result_key}"
            expected_status = "skipped_demo" if result_key == "demonstrations" else (
                "quarantined" if result_key == "quarantined" else "candidate"
            )
            if expected_status != "candidate":
                assert any(row.get("status") == expected_status for row in records)
            results.append({"case": case_name, "status": expected_status})
        finally:
            _cleanup(temp_root)

    root = _new_temp_root(".routing-validation-archive-")
    try:
        worker.ROOT = root
        source_fixture = _fixture("可計算_資料品質警告.xlsx")
        source = root / "Input" / source_fixture.name
        shutil.copy2(source_fixture, source)
        report_name = "庫存差異分析報表_20261201_000001.xlsx"
        report = root / "Input" / report_name
        shutil.copy2(source_fixture, report)
        fingerprint = worker._fingerprint(source)
        real_move = worker.shutil.move

        def simulate_cloud_rename_lock(src, dst):
            if Path(src).resolve() == source.resolve():
                shutil.copy2(src, dst)
                raise PermissionError("simulated sync placeholder rename lock")
            return real_move(src, dst)

        worker.shutil.move = simulate_cloud_rename_lock
        try:
            archived = worker.archive_files(types.SimpleNamespace(
                input_file=f"Input/{source.name}", report_name=report_name,
                run_id="run_routing_archive", execution_id="routing-test",
                started_at="2026-12-02T00:00:00+08:00", app_mode="test",
                fingerprint=fingerprint, summary={"net_variance_cost": 0, "absolute_variance_cost": 0},
            ))
        finally:
            worker.shutil.move = real_move
        assert archived["status"] == "success" and archived["source_cleanup_pending"] is True
        assert source.is_file() and (root / archived["archive_path"]).is_file()
        worker.finalize_run({
            "run_id": "run_routing_archive", "started_at": "2026-12-02T00:00:00+08:00",
            "finished_at": "2026-12-02T00:00:01+08:00", "duration_ms": 1000,
            "app_mode": "test", "input_file": f"Input/{source.name}",
            "status": "notified", "fingerprint": fingerprint,
        })
        rescanned = worker.scan_inputs()
        assert rescanned["files"] == [] and len(rescanned["skipped_duplicates"]) == 1
        results.append({"case": "archive_permission_fallback", "status": "archived_copy_verified",
                        "source_retained": True, "rescan": "skipped_duplicate"})
    finally:
        _cleanup(root)

    root = _new_temp_root(".routing-validation-empty-")
    try:
        worker.ROOT = root
        response = worker.scan_inputs()
        classified = worker.log_no_file({"observed_count": 1})
        assert classified["status"] == "classified_only"
        assert worker._read_log_records() == []
        no_file = worker.log_no_file({"observed_count": response["observed_count"]})
        assert response["observed_count"] == 0 and no_file["status"] == "no_file"
        results.append({"case": "classified_without_calculable_files", "status": "classified_only"})
        results.append({"case": "empty_input", "status": "no_file"})
    finally:
        _cleanup(root)

    print(json.dumps({"passed": True, "cases": results}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
