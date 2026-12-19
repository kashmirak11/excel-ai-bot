import argparse
import hashlib
import json
import logging
import shutil
from copy import copy
from datetime import datetime, timezone
from enum import Enum
from pathlib import Path
from typing import Any, Literal, Optional

from openpyxl import load_workbook
from pydantic import BaseModel, Field, ValidationError, field_validator


# ---------------------------------------------------------------------------
# 1. Domain Schema & Validation Rules (Pydantic)
# ---------------------------------------------------------------------------
class OrderStatus(str, Enum):
    PENDING = "Pending"
    CONFIRMED = "Confirmed"
    SHIPPED = "Shipped"
    DELIVERED = "Delivered"
    CANCELLED = "Cancelled"


class OrderFields(BaseModel):
    customer_name: Optional[str] = Field(default=None, min_length=1)
    status: Optional[OrderStatus] = None
    carrier: Optional[str] = Field(default=None, min_length=1)
    quantity: Optional[int] = Field(default=None, ge=0)
    total_amount: Optional[float] = Field(default=None, ge=0)


class UpsertOperation(BaseModel):
    action: Literal["upsert"] = "upsert"
    match_column: Literal["order_id"] = "order_id"
    match_value: str = Field(..., min_length=3, description="Unique order identifier, e.g. ORD-1042")
    confidence: float = Field(..., ge=0.0, le=1.0)
    event_id: str = Field(..., min_length=1, description="Idempotency key for this update")
    fields: OrderFields

    @field_validator("match_value")
    @classmethod
    def normalize_order_id(cls, v: str) -> str:
        return v.strip().upper()


class ExtractionPayload(BaseModel):
    operations: list[UpsertOperation] = Field(default_factory=list)


# ---------------------------------------------------------------------------
# 2. Logging Setup (Explicit Path)
# ---------------------------------------------------------------------------
def setup_logger(log_path: Path) -> logging.Logger:
    log_path.parent.mkdir(parents=True, exist_ok=True)
    logger = logging.getLogger("excel_ai_upsert")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()

    formatter = logging.Formatter("%(asctime)s | %(levelname)-8s | %(message)s")

    stream_handler = logging.StreamHandler()
    stream_handler.setFormatter(formatter)

    file_handler = logging.FileHandler(log_path, encoding="utf-8")
    file_handler.setFormatter(formatter)

    logger.addHandler(stream_handler)
    logger.addHandler(file_handler)
    return logger


# ---------------------------------------------------------------------------
# 3. JSON Normalization & Per-Item Quarantine
# ---------------------------------------------------------------------------
def _default_event_id(item: dict[str, Any], index: int) -> str:
    digest = hashlib.sha256(json.dumps(item, sort_keys=True, default=str).encode("utf-8")).hexdigest()[:12]
    return f"json-{index}-{digest}"


def quarantine_item(
    review_path: Path,
    reason: str,
    payload: Any,
    source_file: Optional[str] = None,
    logger: Optional[logging.Logger] = None,
) -> None:
    review_path.parent.mkdir(parents=True, exist_ok=True)
    entry = {
        "timestamp": datetime.now(timezone.utc).isoformat(),
        "source_file": source_file,
        "reason": reason,
        "payload": payload,
    }
    with review_path.open("a", encoding="utf-8") as f:
        f.write(json.dumps(entry, default=str) + "\n")
    if logger:
        key_hint = payload.get("match_value") if isinstance(payload, dict) else "raw_item"
        logger.warning("Quarantined item (%s) from %s: %s", reason, source_file or "inline", key_hint)


def normalize_item_to_operation(item: Any, index: int) -> UpsertOperation:
    if not isinstance(item, dict):
        raise ValueError(f"Expected JSON object at index {index}, got {type(item).__name__}")

    if "match_value" in item and "fields" in item:
        normalized = {
            "action": item.get("action", "upsert"),
            "match_column": item.get("match_column", "order_id"),
            "match_value": item["match_value"],
            "confidence": item.get("confidence", 1.0),
            "event_id": item.get("event_id") or _default_event_id(item, index),
            "fields": item["fields"],
        }
    else:
        order_id = item.get("order_id")
        if not order_id:
            raise ValueError(f"Missing 'order_id' in JSON item at index {index}")
        fields = {
            k: v
            for k, v in item.items()
            if k in {"customer_name", "status", "carrier", "quantity", "total_amount"}
        }
        normalized = {
            "action": "upsert",
            "match_column": "order_id",
            "match_value": order_id,
            "confidence": item.get("confidence", 1.0),
            "event_id": item.get("event_id") or _default_event_id(item, index),
            "fields": fields,
        }

    return UpsertOperation.model_validate(normalized)


def parse_json_file_with_quarantine(
    json_path: Path,
    review_path: Path,
    logger: logging.Logger,
) -> tuple[list[UpsertOperation], int]:
    """Parse a .json file, quarantining invalid rows without aborting the file."""
    raw_text = json_path.read_text(encoding="utf-8")
    data = json.loads(raw_text)

    if isinstance(data, dict) and "operations" in data:
        raw_items = data["operations"]
        if not isinstance(raw_items, list):
            raise ValueError("'operations' must be a list")
    elif isinstance(data, list):
        raw_items = data
    elif isinstance(data, dict):
        raw_items = [data]
    else:
        raise ValueError(f"Unsupported top-level JSON type: {type(data).__name__}")

    valid_ops: list[UpsertOperation] = []
    bad_items = 0

    for idx, item in enumerate(raw_items):
        try:
            op = normalize_item_to_operation(item, idx)
            valid_ops.append(op)
        except (ValidationError, ValueError, KeyError, TypeError) as exc:
            bad_items += 1
            quarantine_item(
                review_path=review_path,
                reason=f"schema_error: {exc}",
                payload=item,
                source_file=json_path.name,
                logger=logger,
            )

    return valid_ops, bad_items


# ---------------------------------------------------------------------------
# 4. Idempotency State Helpers
# ---------------------------------------------------------------------------
def load_seen_events(state_path: Path) -> set[str]:
    if not state_path.exists():
        return set()
    return set(json.loads(state_path.read_text(encoding="utf-8")))


def save_seen_events(state_path: Path, seen: set[str]) -> None:
    state_path.parent.mkdir(parents=True, exist_ok=True)
    state_path.write_text(json.dumps(sorted(seen), indent=2), encoding="utf-8")


# ---------------------------------------------------------------------------
# 5. Deterministic Excel Upsert (openpyxl)
# ---------------------------------------------------------------------------
def copy_row_style(ws, src_row: int, dst_row: int, max_col: int) -> None:
    """Copy cell styles and row height from src_row to dst_row."""
    if src_row < 2 or src_row == dst_row:
        return

    src_dim = ws.row_dimensions.get(src_row)
    if src_dim and src_dim.height is not None:
        ws.row_dimensions[dst_row].height = src_dim.height

    for col_idx in range(1, max_col + 1):
        src_cell = ws.cell(src_row, col_idx)
        dst_cell = ws.cell(dst_row, col_idx)

        if src_cell.has_style:
            dst_cell.font = copy(src_cell.font)
            dst_cell.fill = copy(src_cell.fill)
            dst_cell.border = copy(src_cell.border)
            dst_cell.alignment = copy(src_cell.alignment)
            dst_cell.number_format = src_cell.number_format
            dst_cell.protection = copy(src_cell.protection)

def upsert_excel(
    xlsx_path: Path,
    operations: list[UpsertOperation],
    backup_dir: Path,
    review_path: Path,
    seen_events: set[str],
    logger: logging.Logger,
    source_file: str,
    sheet_name: str = "Orders",
    confidence_threshold: float = 0.75,
) -> dict[str, int]:
    if not xlsx_path.exists():
        raise FileNotFoundError(f"Workbook not found: {xlsx_path}")

    stats = {"updated": 0, "inserted": 0, "skipped_duplicate": 0, "quarantined": 0}

    # Timestamped backup before mutating
    backup_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_file = backup_dir / f"{xlsx_path.stem}_{stamp}{xlsx_path.suffix}"
    shutil.copy2(xlsx_path, backup_file)
    logger.info("Created backup: %s", backup_file)

    wb = load_workbook(xlsx_path)
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"Sheet '{sheet_name}' not found. Available: {wb.sheetnames}")
    ws = wb[sheet_name]

    headers: dict[str, int] = {}
    for col_idx in range(1, ws.max_column + 1):
        val = ws.cell(1, col_idx).value
        if isinstance(val, str) and val.strip():
            headers[val.strip()] = col_idx

    key_col_name = "order_id"
    if key_col_name not in headers:
        raise ValueError(f"Missing required header '{key_col_name}' in sheet '{sheet_name}'.")
    key_col = headers[key_col_name]

    row_lookup: dict[str, int] = {}
    for r in range(2, ws.max_row + 1):
        existing_key = ws.cell(r, key_col).value
        if existing_key is not None:
            row_lookup[str(existing_key).strip().upper()] = r

    for op in operations:
        op_dict = op.model_dump(mode="json")

        if op.event_id in seen_events:
            logger.info("Skipping duplicate event_id=%s (%s)", op.event_id, op.match_value)
            stats["skipped_duplicate"] += 1
            continue

        if op.confidence < confidence_threshold:
            quarantine_item(
                review_path=review_path,
                reason=f"confidence {op.confidence:.2f} < {confidence_threshold:.2f}",
                payload=op_dict,
                source_file=source_file,
                logger=logger,
            )
            stats["quarantined"] += 1
            continue

        updates = {k: v for k, v in op.fields.model_dump(mode="json").items() if v is not None}
        if not updates:
            quarantine_item(
                review_path=review_path,
                reason="no non-null fields to update",
                payload=op_dict,
                source_file=source_file,
                logger=logger,
            )
            stats["quarantined"] += 1
            continue

        target_key = op.match_value
        if target_key in row_lookup:
            target_row = row_lookup[target_key]
            action_taken = "updated"
            stats["updated"] += 1
        else:
            target_row = ws.max_row + 1
            if target_row > 2:
                copy_row_style(ws, src_row=target_row - 1, dst_row=target_row, max_col=ws.max_column)
            ws.cell(target_row, key_col, target_key)
            row_lookup[target_key] = target_row
            action_taken = "inserted"
            stats["inserted"] += 1

        for col_name, value in updates.items():
            if col_name in headers:
                ws.cell(target_row, headers[col_name], value)
            else:
                logger.warning("Column '%s' not in sheet headers; ignoring value '%s'", col_name, value)

        if "updated_at" in headers:
            ws.cell(target_row, headers["updated_at"], datetime.now().isoformat(timespec="seconds"))

        seen_events.add(op.event_id)
        logger.info("%s row %d for %s: %s", action_taken.upper(), target_row, target_key, updates)

    wb.save(xlsx_path)
    logger.info("Saved %s | File stats: %s", xlsx_path, stats)
    return stats


def _unique_dest_path(dest_dir: Path, filename: str, suffix_tag: str) -> Path:
    dest_dir.mkdir(parents=True, exist_ok=True)
    p = Path(filename)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    candidate = dest_dir / f"{p.stem}_{stamp}_{suffix_tag}{p.suffix}"
    counter = 1
    while candidate.exists():
        candidate = dest_dir / f"{p.stem}_{stamp}_{suffix_tag}_{counter}{p.suffix}"
        counter += 1
    return candidate


# ---------------------------------------------------------------------------
# 6. Batch Folder Runner
# ---------------------------------------------------------------------------
def run_batch_folder(
    base_dir: Path = Path("."),
    xlsx_rel: Path = Path("master/orders.xlsx"),
    sheet_name: str = "Orders",
    confidence_threshold: float = 0.75,
) -> dict[str, int]:
    base_dir = base_dir.resolve()
    xlsx_path = (base_dir / xlsx_rel).resolve()
    incoming_dir = base_dir / "incoming"
    processing_dir = incoming_dir / "processing"
    archive_dir = base_dir / "archive"
    review_dir = base_dir / "review"
    review_path = review_dir / "needs_review.jsonl"
    backups_dir = base_dir / "backups"
    logs_dir = base_dir / "logs"
    state_path = base_dir / "state/processed_events.json"

    for d in (incoming_dir, processing_dir, archive_dir, review_dir, backups_dir, logs_dir, state_path.parent):
        d.mkdir(parents=True, exist_ok=True)

    logger = setup_logger(logs_dir / "excel_upsert.log")
    seen_events = load_seen_events(state_path)

    totals = {
        "files_processed": 0,
        "files_failed": 0,
        "updated": 0,
        "inserted": 0,
        "skipped_duplicate": 0,
        "quarantined": 0,
    }

    json_files = sorted(
        p for p in incoming_dir.glob("*.json") if p.is_file()
    )
    if not json_files:
        logger.info("No .json files found in %s", incoming_dir)
        return totals

    for src_file in json_files:
        staged_file = processing_dir / src_file.name
        if staged_file.exists():
            staged_file = _unique_dest_path(processing_dir, src_file.name, "staged")

        shutil.move(str(src_file), str(staged_file))
        logger.info("Staged %s -> %s", src_file.name, staged_file)

        try:
            ops, bad_items = parse_json_file_with_quarantine(
                json_path=staged_file,
                review_path=review_path,
                logger=logger,
            )

            file_stats = upsert_excel(
                xlsx_path=xlsx_path,
                operations=ops,
                backup_dir=backups_dir,
                review_path=review_path,
                seen_events=seen_events,
                logger=logger,
                source_file=src_file.name,
                sheet_name=sheet_name,
                confidence_threshold=confidence_threshold,
            )

            totals["files_processed"] += 1
            totals["updated"] += file_stats["updated"]
            totals["inserted"] += file_stats["inserted"]
            totals["skipped_duplicate"] += file_stats["skipped_duplicate"]
            totals["quarantined"] += file_stats["quarantined"] + bad_items

            save_seen_events(state_path, seen_events)

            dest = _unique_dest_path(archive_dir, src_file.name, "ok")
            shutil.move(str(staged_file), str(dest))
            logger.info("Archived %s -> %s", src_file.name, dest)

        except Exception as exc:
            totals["files_failed"] += 1
            logger.exception("Failed processing %s: %s", src_file.name, exc)
            quarantine_item(
                review_path=review_path,
                reason=f"file_error: {exc}",
                payload={"filename": src_file.name},
                source_file=src_file.name,
                logger=logger,
            )
            dest = _unique_dest_path(review_dir, src_file.name, "failed")
            shutil.move(str(staged_file), str(dest))
            logger.info("Moved failed file to review: %s", dest)

    logger.info("Batch complete | Totals: %s", totals)
    return totals


def main() -> None:
    parser = argparse.ArgumentParser(description="Apply AI-extracted JSON updates to an Excel workbook.")
    parser.add_argument(
        "--base-dir",
        type=Path,
        default=Path(__file__).resolve().parent,
        help="Project folder containing incoming/, master/, archive/ ... (default: script folder)",
    )
    parser.add_argument("--threshold", type=float, default=0.75, help="Minimum confidence to apply an update")
    args = parser.parse_args()

    totals = run_batch_folder(
        base_dir=args.base_dir,
        xlsx_rel=Path("master/orders.xlsx"),
        sheet_name="Orders",
        confidence_threshold=args.threshold,
    )
    print("Batch complete:", totals)


if __name__ == "__main__":
    main()
