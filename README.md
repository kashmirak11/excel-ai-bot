# 📊 Excel AI Upsert Bot

> A safe, idempotent pipeline that takes **AI‑extracted JSON updates** and applies them to an **Excel workbook** — with validation, confidence gating, duplicate protection, automatic backups and a human‑review queue.

![Python](https://img.shields.io/badge/python-3.10%2B-blue) ![License](https://img.shields.io/badge/license-MIT-green) ![Tests](https://img.shields.io/badge/tests-pytest-brightgreen)

## Why this exists

LLMs are good at turning messy text (emails, chats, tickets) into structured JSON — but you should never let their output write directly into a business spreadsheet. This project is the **safety layer** between the AI and Excel:

| Problem | How it is handled |
|---|---|
| AI returns a typo'd status (`Delivred`) | Pydantic enum validation → **quarantined** |
| AI returns nonsense (`quantity: -3`) | Range validation → **quarantined** |
| AI is unsure (`confidence: 0.42`) | Below threshold (default 0.75) → **quarantined** |
| Same message processed twice | `event_id` idempotency → **skipped** |
| Corrupt / half-written JSON file | File moved to `review/`, batch keeps going |
| Bad write ruins the workbook | Timestamped **backup** before every change |
| Order doesn't exist yet | Row is **inserted**, formatting copied from the row above |

## Demo

| Before | After |
|---|---|
| ![before](docs/img/before.png) | ![after](docs/img/after.png) |

**Summary sheet recalculates automatically**

![summary](docs/img/summary.png)

**Bad rows are quarantined, not written**

![quarantine](docs/img/review.png)

**Audit log**

![log](docs/img/log.png)


## How it works

```mermaid
flowchart LR
    A[AI / upstream system] -->|drops .json| B[incoming/]
    B --> C[processing/]
    C --> D{Parse + validate<br/>Pydantic}
    D -->|bad item| Q[(review/needs_review.jsonl)]
    D -->|valid| E{Duplicate event_id?}
    E -->|yes| S[skip]
    E -->|no| F{confidence >= 0.75?}
    F -->|no| Q
    F -->|yes| G[Backup xlsx → upsert row]
    G --> H[master/orders.xlsx]
    G --> I[archive/ *_ok.json]
    D -->|corrupt file| J[review/ *_failed.json]
```

## Project structure

```
excel-ai-bot/
├── excel_ai_upsert.py        # main script
├── requirements.txt
├── run_scheduled.bat         # Windows Task Scheduler entry point
├── sample_data/
│   ├── master/orders.xlsx    # starting workbook (Orders + Summary sheets)
│   └── incoming/*.json       # 7 test scenarios (see below)
├── scripts/run_demo.py       # one-command demo
├── tests/test_upsert.py      # pytest suite
└── docs/demo_output.md       # generated before/after report
```

Folders created automatically at runtime (git‑ignored): `incoming/ archive/ review/ backups/ logs/ state/`

## Quick start

```bash
git clone https://github.com/<your-username>/excel-ai-bot.git
cd excel-ai-bot

python -m venv .venv
# Windows:  .venv\Scripts\activate
# Mac/Linux: source .venv/bin/activate

pip install -r requirements.txt
python scripts/run_demo.py
```

Then open `demo_run/master/orders.xlsx` and `docs/demo_output.md`.

## Run on your own data

1. Create `master/orders.xlsx` with a sheet named **Orders** and headers in row 1:
   `order_id | customer_name | status | carrier | quantity | total_amount | updated_at`
2. Drop `.json` files into `incoming/`
3. Run `python excel_ai_upsert.py` (optional: `--base-dir D:\path\to\project --threshold 0.8`)

### Accepted JSON formats

```jsonc
// 1. Flat object
{"order_id": "ORD-1045", "status": "Shipped", "carrier": "FedEx", "event_id": "evt-1", "confidence": 0.95}

// 2. List of flat objects
[ {"order_id": "ORD-1042", "status": "Delivered", "event_id": "evt-2", "confidence": 0.99} ]

// 3. Operations envelope
{"operations": [{
  "action": "upsert", "match_column": "order_id", "match_value": "ORD-1043",
  "confidence": 0.92, "event_id": "evt-3",
  "fields": {"status": "Confirmed", "carrier": "Delhivery"}
}]}
```

Valid `status` values: `Pending`, `Confirmed`, `Shipped`, `Delivered`, `Cancelled`.
`event_id` is the idempotency key — if omitted, a hash of the item is used.

## Test scenarios included

| File | Demonstrates | Expected result |
|---|---|---|
| `01_list_upsert_and_insert` | List with 1 update + 1 new order | 1 updated, 1 inserted |
| `02_single_object_update` | Single flat object | 1 updated |
| `03_operations_envelope` | Envelope format | 1 updated, 1 inserted |
| `04_duplicate_retry_test` | Same `event_id` replayed | 1 skipped |
| `05_quarantine_bad_rows` | Typo status, negative qty, low confidence, 1 good row | 3 quarantined, 1 inserted |
| `06_corrupt_file_test` | Invalid JSON | file moved to `review/`, run continues |
| `07_scheduler_demo_update` | Scheduler demo | 1 updated |

Totals when run together: `files_processed 6 · files_failed 1 · updated 4 · inserted 3 · skipped_duplicate 1 · quarantined 3`

## Scheduling (Windows Task Scheduler)

1. Edit the path inside `run_scheduled.bat`.
2. Task Scheduler → **Create Task** → Triggers: *Daily, repeat every 1 minute* → Actions: *Start a program* → `run_scheduled.bat`.
3. Check `logs/excel_upsert.log`.

On Linux/Mac use cron: `* * * * * cd /path/excel-ai-bot && .venv/bin/python excel_ai_upsert.py`

## Tests

```bash
pip install -r requirements-dev.txt
pytest
```

## Notes & limitations

- The script is the **deterministic apply step**; generating the JSON (e.g. with an LLM) happens upstream.
- Close the workbook in Excel before a run — an open file is locked on Windows.
- Single-writer design: don't run two instances against the same workbook at once.
- Currently keyed on `order_id` and a sheet named `Orders`; both are easy to generalise.

## License

MIT
