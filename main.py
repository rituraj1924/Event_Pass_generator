"""
main.py
=======
CLI runner for the Freshers' Party 2026 Pass Generator.
Reads a Google Forms Excel export and generates + emails passes in bulk.

TIP: For a GUI experience, run: python gui_app.py

Usage:
    python main.py
"""

from __future__ import annotations

import io
import logging
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd

# Force UTF-8 on Windows console
if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")
    sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding="utf-8", errors="replace")

# ============================================================================
# ─────────────────────────── CONFIGURATION ──────────────────────────────────
# ============================================================================

# ── SMTP / Email credentials ─────────────────────────────────────────────────
SMTP_HOST       = "smtp.gmail.com"
SMTP_PORT       = 587
SENDER_EMAIL    = "sharmaprachi57603@gmail.com"
SENDER_PASSWORD = "ysfm mwgg hvke jvid"
SENDER_NAME     = "Freshers' Party 2026 Committee"

# ── Event details ─────────────────────────────────────────────────────────────
EVENT_NAME      = "Freshers' Party 2026"
EVENT_SUBTITLE  = "Freshtastic Fusion"
EVENT_DATE      = "11 September 2026"
EVENT_TIME      = "11:00 AM - 4:00 PM"
EVENT_VENUE     = "Kasturba DSEU Pitampura Campus"
DRESS_CODE      = "Casual / Traditional"
GATES_OPEN      = "11:00 AM"

# ── Banner image (put your banner.jpg in the same folder) ────────────────────
BANNER_PATH: str | None = str(Path(__file__).parent / "banner.jpg")

# ── Input / output paths ──────────────────────────────────────────────────────
EXCEL_FILE = "responses.xlsx"
OUTPUT_DIR = Path("output") / "passes"

# ── Behaviour flags ───────────────────────────────────────────────────────────
DRY_RUN       = True    # True = generate passes but do NOT send emails
ATTACH_PDF    = True    # attach PDF as well as PNG
SKIP_EXISTING = True    # skip attendees whose pass file already exists

# ============================================================================
# ─────────────────────────── END OF CONFIGURATION ───────────────────────────
# ============================================================================

try:
    import importlib.util as _ilu, sys as _sys
    _spec = _ilu.spec_from_file_location("pass_gen", Path(__file__).parent / "pass.py")
    pass_gen = _ilu.module_from_spec(_spec)
    _sys.modules["pass_gen"] = pass_gen
    _spec.loader.exec_module(pass_gen)
    generate_pass    = pass_gen.generate_pass
    _serial_from_utr = pass_gen._serial_from_utr
    from email_distributor import send_pass_email
except ImportError as exc:
    print(f"[ERROR] Import error: {exc}")
    sys.exit(1)

# ── Logging ───────────────────────────────────────────────────────────────────
LOG_FILE = Path("output") / "send_log.txt"
LOG_FILE.parent.mkdir(parents=True, exist_ok=True)
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
    handlers=[
        logging.FileHandler(str(LOG_FILE), encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ],
)
log = logging.getLogger(__name__)

# ── Column name map (matches Google Form variations) ─────────────────────────
_COLUMN_MAP = {
    "full_name":      ["full name", "name", "student name", "attendee name"],
    "branch":         ["branch", "department", "dept"],
    "year":           ["year", "year of study"],
    "phone":          ["phone number", "phone", "mobile", "mobile number", "contact number"],
    "transaction_id": ["transaction id", "transaction", "payment id", "txn id", "txn"],
    "email_address":  ["email address", "email", "e-mail", "e-mail address"],
    "utr_number":     ["utr number", "utr", "utr ref", "payment reference"],
}


def _normalise_columns(df: pd.DataFrame) -> pd.DataFrame:
    col_lower = {c.lower().strip(): c for c in df.columns}
    rename = {}
    for standard, variants in _COLUMN_MAP.items():
        for v in variants:
            if v in col_lower:
                rename[col_lower[v]] = standard
                break
    return df.rename(columns=rename)


def _get(row: pd.Series, field: str) -> str:
    val = row.get(field, "")
    if pd.isna(val):
        return ""
    return str(val).strip()


def process_excel(excel_path: str | Path) -> None:
    excel_path = Path(excel_path)
    if not excel_path.exists():
        log.error("[ERROR] Excel file not found: %s", excel_path)
        sys.exit(1)

    log.info("=" * 70)
    log.info("  Freshers Party 2026 - Pass Generator")
    log.info("  Mode: %s", "DRY RUN (no emails)" if DRY_RUN else "LIVE")
    log.info("  Started: %s", datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    log.info("=" * 70)

    df = pd.read_excel(excel_path, dtype=str)
    df = _normalise_columns(df)

    total = len(df)
    ok = skip = warn = fail = 0

    for idx, row in df.iterrows():
        row_num = idx + 2

        full_name      = _get(row, "full_name")
        branch         = _get(row, "branch")
        year           = _get(row, "year")
        phone          = _get(row, "phone")
        transaction_id = _get(row, "transaction_id")
        email_address  = _get(row, "email_address")
        utr_number     = _get(row, "utr_number")

        # Validate
        if not email_address:
            log.warning("[SKIP] Row %d - Missing email: %s", row_num, full_name or "Unknown")
            warn += 1
            continue
        if not utr_number and not transaction_id:
            log.warning("[SKIP] Row %d - Missing UTR/TxnID: %s", row_num, full_name)
            warn += 1
            continue

        # Resume check
        unique_key = utr_number or transaction_id
        safe_key = "".join(c if c.isalnum() or c in "-_" else "_" for c in unique_key)
        png_path = OUTPUT_DIR / f"pass_{safe_key}.png"
        if SKIP_EXISTING and png_path.exists():
            log.info("[SKIP] Already exists: %s <%s>", full_name, email_address)
            skip += 1
            continue

        # Generate pass
        try:
            result = generate_pass(
                full_name=full_name, branch=branch, year=year,
                phone=phone, transaction_id=transaction_id,
                email=email_address, utr_number=utr_number,
                output_dir=OUTPUT_DIR,
                event_name=EVENT_NAME, event_subtitle=EVENT_SUBTITLE,
                event_date=EVENT_DATE, event_time=EVENT_TIME,
                event_venue=EVENT_VENUE, banner_path=BANNER_PATH,
            )
            log.info("[PASS] Generated: %s", result["png"].name)
        except Exception as exc:
            log.error("[FAIL] Pass gen error for %s: %s", full_name, exc)
            fail += 1
            continue

        # Send email
        try:
            send_pass_email(
                smtp_host=SMTP_HOST, smtp_port=SMTP_PORT,
                sender_email=SENDER_EMAIL, sender_password=SENDER_PASSWORD,
                sender_name=SENDER_NAME,
                recipient_email=email_address, recipient_name=full_name,
                enrollment_number=transaction_id or "N/A",
                utr_number=utr_number,
                serial=result["serial"],
                event_name=EVENT_NAME, event_date=EVENT_DATE,
                event_venue=EVENT_VENUE, dress_code=DRESS_CODE,
                gates_open=GATES_OPEN,
                pass_png_path=result["png"],
                pass_pdf_path=result["pdf"] if ATTACH_PDF else None,
                dry_run=DRY_RUN,
            )
            ok += 1
            if DRY_RUN:
                log.info("[OK] [DRY RUN] Pass ready: %s <%s> | %s", full_name, email_address, result["serial"])
            else:
                log.info("[SENT] Email to %s <%s> | %s", full_name, email_address, result["serial"])
        except Exception as exc:
            log.error("[FAIL] Email error for %s <%s>: %s", full_name, email_address, exc)
            fail += 1

    log.info("")
    log.info("=" * 70)
    log.info("  SUMMARY | Total:%d  OK:%d  Skipped:%d  Missing:%d  Failed:%d",
             total, ok, skip, warn, fail)
    log.info("  Passes : %s", OUTPUT_DIR.resolve())
    log.info("  Log    : %s", LOG_FILE.resolve())
    log.info("=" * 70)
    if DRY_RUN:
        log.info("  [INFO] Set DRY_RUN = False to send real emails.")


if __name__ == "__main__":
    print("[INFO] For a GUI, run: python gui_app.py")
    process_excel(EXCEL_FILE)
