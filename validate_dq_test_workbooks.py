"""Run end-to-end worker checks using the synthetic DQ workbooks."""
from __future__ import annotations

import json
import os
import shutil
import sys
import tempfile
import time
import types
import uuid
from pathlib import Path

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parent
os.environ["INVENTORY_DATA_DIR"] = str(ROOT)
os.environ["APP_MODE"] = "test"
os.environ["INVENTORY_MASTER_FILE"] = ""
os.environ["DQ_DUPLICATE_SKU_POLICY"] = "block"

# The workspace Python bundle omits FastAPI/Pydantic. Stub only their route
# registration surfaces so the actual /run handler function can be exercised.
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


def main():
    source_dir = ROOT / "測試資料"
    scenarios = [
        ("DQ_異常整合測試.xlsx", "dq_blocked", {"duplicate_sku", "missing_mapping", "uom_mismatch"}, "block", 2, 6),
        ("DQ_警示續算測試.xlsx", "success", {"missing_mapping", "uom_mismatch"}, "block", 4, 3),
        ("DQ_主檔不存在測試.xlsx", "dq_blocked", {"master_missing"}, "block", 0, 0),
        ("DQ_異常整合測試.xlsx", "success", {"duplicate_sku", "missing_mapping", "uom_mismatch"}, "warn", 2, 6),
    ]
    results = []
    with tempfile.TemporaryDirectory(prefix="inventory-dq-validation-") as temp_dir:
        test_root = Path(temp_dir).resolve()
        for folder in ("Input", "Report", "Archive", "Quarantine", "Logs", "Demo"):
            (test_root / folder).mkdir()
        worker.ROOT = test_root
        for index, (filename, expected, expected_types, duplicate_policy, valid_count, excluded_count) in enumerate(scenarios):
            if index:
                time.sleep(1.05)  # Reports use second-level timestamps.
            source = source_dir / filename
            destination = test_root / "Input" / filename
            shutil.copy2(source, destination)
            test_book = load_workbook(destination)
            test_book["測試案例"].append(["測試批次", uuid.uuid4().hex[:8]])
            test_book.save(destination)
            test_book.close()
            worker.analysis.DQ_DUPLICATE_SKU_POLICY = duplicate_policy
            result = worker.run_analysis(
                input_file=f"Input/{filename}",
                run_id=f"run_dqtest_{uuid.uuid4().hex[:10]}",
                app_mode="test",
                execution_id="dq-test",
            )
            dq = result.get("data_quality") or result.get("summary", {}).get("data_quality") or {}
            actual = result.get("status")
            if actual != expected:
                raise AssertionError(f"{filename}: expected {expected}, got {actual}")
            if expected == "dq_blocked":
                kinds = {item.get("type") for item in dq.get("blocking_errors", []) + dq.get("warnings", [])}
                if not expected_types.issubset(kinds):
                    raise AssertionError(f"DQ checks missing: {sorted(expected_types - kinds)}")
            else:
                if not dq.get("passed") or dq.get("valid_rows_count") != valid_count or dq.get("excluded_rows_count") != excluded_count:
                    raise AssertionError(f"Unexpected warning-only counts: {dq}")
                if not expected_types.issubset({w.get("type") for w in dq.get("warnings", [])}):
                    raise AssertionError("Warning-only case did not preserve both DQ warning types")
                report = result.get("report")
                if not report or not (test_root / "Input" / report).is_file():
                    raise AssertionError("Worker did not create the expected cost report")
                if result.get("summary", {}).get("data_quality", {}).get("excluded_rows_count") != excluded_count:
                    raise AssertionError("Worker report summary omitted DQ exclusion counts")
            worker._release_fingerprint(result.get("fingerprint"))
            results.append({
                "file": filename,
                "expected_status": expected,
                "duplicate_policy": duplicate_policy,
                "actual_status": actual,
                "passed": True,
                "blocking_types": sorted({item.get("type") for item in dq.get("blocking_errors", [])}),
                "warning_types": sorted({item.get("type") for item in dq.get("warnings", [])}),
                "valid_rows_count": dq.get("valid_rows_count"),
                "excluded_rows_count": dq.get("excluded_rows_count"),
                "report_name": result.get("report"),
            })
    print(json.dumps({"status": "passed", "scenarios": results}, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
