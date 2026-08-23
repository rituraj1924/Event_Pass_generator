# 🎉 Automated Event Pass Generator & Email Distributor

A Python automation system that reads a Google Forms Excel export, generates
beautiful personalised event passes (PNG + PDF), and emails them to attendees.

---

## 📁 Project Structure

```
pass generetor/
├── main.py                 # ← Run this (main workflow)
├── antigravity_pass.py     # Pass design & generation engine
├── email_distributor.py    # SMTP email client
├── create_sample_excel.py  # Generate sample test data
├── requirements.txt        # Python dependencies
├── responses.xlsx          # ← Your Google Forms export goes here
└── output/
    ├── passes/             # Generated PNG + PDF passes
    └── send_log.txt        # Full send log
```

---

## ⚡ Quick Start

### Step 1 — Install dependencies

```bash
pip install -r requirements.txt
```

### Step 2 — Place your Excel file

Copy your Google Forms `.xlsx` export into the project folder and name it
`responses.xlsx` (or update `EXCEL_FILE` in `main.py`).

**Expected columns:**

| Column Name | Notes |
|---|---|
| Full Name | Attendee's full name |
| Enrollment Number | Unique student ID |
| Branch | e.g. Computer Science |
| Year | e.g. 1st |
| Section | e.g. A |
| Phone Number | |
| Email Address | Recipient email |
| UTR Number | Payment reference |

> Column names are matched case-insensitively and common variations are
> recognised automatically (e.g. "Roll No", "Mobile Number", "E-mail", etc.)

### Step 3 — Generate sample test data (optional)

```bash
python create_sample_excel.py
```

This creates a `responses.xlsx` with 7 test attendees (2 rows intentionally
invalid to demonstrate skip logic).

### Step 4 — Configure `main.py`

Open `main.py` and edit the **CONFIGURATION** block at the top:

```python
SMTP_HOST       = "smtp.gmail.com"
SMTP_PORT       = 587
SENDER_EMAIL    = "your@gmail.com"
SENDER_PASSWORD = "your_app_password_here"
SENDER_NAME     = "Freshers' Party Committee"

EVENT_NAME  = "Freshers' Party 2025"
EVENT_DATE  = "15 September 2025"
EVENT_VENUE = "College Auditorium, Main Campus"
DRESS_CODE  = "Smart Casual / Traditional"
GATES_OPEN  = "5:30 PM"

LOGO_PATH  = None     # or r"C:\path\to\logo.png"
EXCEL_FILE = "responses.xlsx"
DRY_RUN    = True     # ← Set False when ready to send real emails
```

### Step 5 — Test in Dry-Run mode

```bash
python main.py
```

With `DRY_RUN = True`, passes are generated and saved to `output/passes/` but
**no emails are sent**. Open the PNG/PDF files to verify the design.

### Step 6 — Go live

1. Set `DRY_RUN = False` in `main.py`.
2. Set up a Gmail App Password (see below).
3. Run `python main.py` — emails are sent automatically!

---

## 🔐 Gmail App Password Setup

Gmail requires an **App Password** when 2-Factor Authentication is enabled
(which is highly recommended). Standard Gmail passwords will NOT work with SMTP.

1. Go to your Google Account → **Security**
2. Under **"How you sign in to Google"**, enable **2-Step Verification**
3. Back in Security, search for **"App passwords"**
4. Create a new App Password → select **Mail** + **Windows Computer**
5. Google generates a **16-character password** (e.g. `abcd efgh ijkl mnop`)
6. Copy it (without spaces) into `SENDER_PASSWORD` in `main.py`

> ⚠️ Never commit your `SENDER_PASSWORD` to version control.

---

## 🖼️ Pass Design

Each generated pass includes:

- **Dark gradient background** (deep navy → rich purple-black) with starfield
- **Neon accent banner** with the event name in glowing typography
- **Event details** — date and venue
- **Attendee info grid** — Name, Enrollment No, Branch, Year, Section, Phone
- **Payment Verified ✓** badge (neon green) with UTR reference
- **QR Code** encoding: `EVENT|ENROLLMENT|UTR|SERIAL` for gate scanning
- **Unique serial** (`FP25-XXXXXX`) derived deterministically from enrollment no.
- **Holographic accent strips** (top and bottom)

### Adding a Logo / Banner Image

Set `LOGO_PATH` in `main.py` to the absolute path of your PNG/JPG logo:

```python
LOGO_PATH = r"C:\Users\you\Desktop\logo.png"
```

The logo is automatically scaled and centred in the header banner.

---

## ✅ Resume Support

If a run is interrupted, simply re-run `python main.py`. Attendees whose pass
files already exist in `output/passes/` are skipped automatically (`⏭️`).
Only failed or new rows are processed.

---

## 📋 Log Output Example

```
2025-09-01 14:23:01  INFO     ══════════════════════════════════════════════════════════
2025-09-01 14:23:01  INFO       Event Pass Generator  |  Freshers' Party 2025
2025-09-01 14:23:01  INFO       Mode: DRY RUN (no emails sent)
2025-09-01 14:23:02  INFO     🖼️   Pass generated: pass_EN2025001.png
2025-09-01 14:23:02  INFO     ✅  [DRY RUN] Pass ready for Aarav Sharma <aarav@example.com>
2025-09-01 14:23:03  INFO     ⚠️   Row 6 – Skipped (missing enrollment no.): Arjun Nair
2025-09-01 14:23:03  INFO     ⚠️   Row 7 – Skipped (missing email): Divya Krishnan
2025-09-01 14:23:05  INFO     ══════════════════════════════════════════════════════════
2025-09-01 14:23:05  INFO       SUMMARY
2025-09-01 14:23:05  INFO       Total rows   : 7
2025-09-01 14:23:05  INFO       ✅ Processed  : 5
2025-09-01 14:23:05  INFO       ⏭️  Skipped    : 0 (already sent)
2025-09-01 14:23:05  INFO       ⚠️  Missing    : 2 (invalid data)
2025-09-01 14:23:05  INFO       ❌ Failed     : 0
```

---

## 🔧 Troubleshooting

| Issue | Fix |
|---|---|
| `ModuleNotFoundError: qrcode` | Run `pip install "qrcode[pil]"` |
| `SMTPAuthenticationError` | Verify Gmail App Password (not regular password) |
| Column not found | Check column names in Excel — see recognised variants in `main.py` (`_COLUMN_MAP`) |
| QR code blurry | Increase `box_size` in `antigravity_pass.py` → `_make_qr()` |
| Logo not showing | Ensure `LOGO_PATH` is an absolute path and file exists |

---

## 📧 Email Template

Each attendee receives a styled HTML email with:
- A personalised greeting
- Event details card (date, venue, dress code, gates-open time)
- Payment verification confirmation
- Attached PNG pass + PDF pass
- Entry instructions and QR scan reminder

---

*Generated by Antigravity — Automated Event Pass System*
