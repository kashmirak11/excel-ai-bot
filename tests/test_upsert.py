import json
import shutil
from pathlib import Path

import pytest
from openpyxl import load_workbook

from excel_ai_upsert import run_batch_folder

SAMPLE = Path(__file__).resolve().parent.parent / "sample_data"


@pytest.fixture()
def workdir(tmp_path):
    shutil.copytree(SAMPLE / "master", tmp_path / "master")
    (tmp_path / "incoming").mkdir()
    return tmp_path


def _drop(workdir, name, payload):
    (workdir / "incoming" / name).write_text(json.dumps(payload), encoding="utf-8")


def _rows(workdir):
    ws = load_workbook(workdir / "master" / "orders.xlsx")["Orders"]
    return {r[0]: r for r in ws.iter_rows(min_row=2, values_only=True) if r[0]}


def test_update_and_insert(workdir):
    _drop(workdir, "a.json", [
        {"order_id": "ORD-1043", "status": "Confirmed", "event_id": "e1", "confidence": 0.9},
        {"order_id": "ORD-2000", "customer_name": "Test", "status": "Pending", "event_id": "e2", "confidence": 0.9},
    ])
    totals = run_batch_folder(base_dir=workdir)
    rows = _rows(workdir)
    assert totals["updated"] == 1 and totals["inserted"] == 1
    assert rows["ORD-1043"][2] == "Confirmed"
    assert "ORD-2000" in rows


def test_duplicate_event_is_skipped(workdir):
    p = [{"order_id": "ORD-1043", "status": "Shipped", "event_id": "dup", "confidence": 0.9}]
    _drop(workdir, "a.json", p)
    run_batch_folder(base_dir=workdir)
    _drop(workdir, "b.json", p)
    totals = run_batch_folder(base_dir=workdir)
    assert totals["skipped_duplicate"] == 1 and totals["updated"] == 0


def test_bad_rows_are_quarantined(workdir):
    _drop(workdir, "a.json", [
        {"order_id": "ORD-1043", "status": "Delivred", "event_id": "t1", "confidence": 0.9},
        {"order_id": "ORD-1044", "quantity": -3, "event_id": "t2", "confidence": 0.9},
        {"order_id": "ORD-1045", "status": "Delivered", "event_id": "t3", "confidence": 0.3},
    ])
    totals = run_batch_folder(base_dir=workdir)
    assert totals["quarantined"] == 3 and totals["updated"] == 0


def test_corrupt_file_moved_to_review(workdir):
    (workdir / "incoming" / "bad.json").write_text("{ not valid json", encoding="utf-8")
    totals = run_batch_folder(base_dir=workdir)
    assert totals["files_failed"] == 1
    assert list((workdir / "review").glob("bad_*_failed.json"))
