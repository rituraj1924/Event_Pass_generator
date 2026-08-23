# 🎉 Freshers' Party 2026 — Automated Event Pass Generator & Email Distributor 🎉

✨ **Kasturba DSEU Pitampura Campus** ✨  
**Event:** Freshers' Party 2026 — *Freshtastic Fusion*  
**Date:** 11 September 2026 | **Time:** 11:00 AM – 4:00 PM  
**Venue:** Kasturba DSEU Pitampura Campus

An automated desktop application and Python system that reads Google Forms Excel responses, generates high-resolution personalized event passes (PNG + PDF), and automatically delivers them to attendees via email.

---

## 📁 Project Structure

```
pass generetor/
├── 🚀 run.bat              # One-click launcher (auto-installs Python & libraries)
├── 🖥️ gui_app.py           # Full interactive GUI with Live Preview & Batch Dispatch
├── 🖼️ pass.py              # Pass design & high-res generation engine
├── 📧 email_distributor.py  # SMTP email client with responsive HTML template
├── ⚙️ main.py              # Command-line batch runner
├── 🖼️ banner.jpg           # Event banner graphic
├── 📋 requirements.txt     # Python dependencies
└── 📂 output/
    └── passes/             # Generated passes (PNG + PDF)
```

---

## ⚡ Quick Start

### 🚀 Option 1: One-Click Launch (Recommended for Everyone)
Simply **double-click `run.bat`**.  
The script will automatically:
1. Check if Python is installed (and silently download & install Python if missing).
2. Upgrade `pip` and install all required libraries from `requirements.txt`.
3. Launch the **Pass Generator GUI** immediately.

---

### 💻 Option 2: Manual Terminal Run
If you prefer running from the command line:

1. **Install dependencies:**
   ```bash
   pip install -r requirements.txt
   ```

2. **Launch the GUI:**
   ```bash
   python gui_app.py
   ```

3. **Or run via CLI:**
   ```bash
   python main.py
   ```

---

## 🖥️ Graphical User Interface (GUI) Features

Run `python gui_app.py` to open the dark-themed desktop app:

### 1. 📊 Tab 1: Excel Bulk Import
- **Browse & Load**: Select your Google Forms Excel export (`.xlsx`). Shows row count immediately upon loading.
- **Expected Columns**:
  - `Full Name`
  - `Branch`
  - `Year`
  - `Phone Number`
  - `Transaction ID`
  - `Email Address`
  - `UTR Number`
  *(Column matching is case-insensitive and automatically detects common variations)*.

### 2. ✍️ Tab 2: Manual Attendee Entry
- Fill in details manually for on-the-spot registrations.
- **Preview Pass**: Generates the pass and shows a live thumbnail preview on the right panel.
- **Generate & Send Email**: Creates the pass files and immediately sends them to the attendee.

### 3. 🚀 Live Batch Dispatch Popup Modal
When clicking **"Generate & Send Passes"**:
- **Live Counter**: Displays real-time progress (`Processing [12/45]: Priya Patel <priya@example.com>`).
- **Live Progress Bar & Percentage**: Shows real-time completion status.
- **Live Status Cards**:
  - ✅ **Sent / Ready**
  - ⏭️ **Already Exists** (Skipped)
  - ⚠️ **Missing Data** (Missing email or UTR)
  - ❌ **Failed**
- **Completion Report**: Displays a detailed breakdown of all attendees who were **not sent passes** (Name, Email, Reason).
- **📋 Copy Unsent List**: Copy all skipped/failed attendee names and reasons to clipboard with a single click.
- **📂 Open Passes Folder**: Quick shortcut to open the generated files in File Explorer.

---

## 🖼️ Pass Design

Each pass generated in `output/passes/` features:
- **Full-Resolution Event Banner**: "FRESHERS' PARTY 2026 — FRESHTASTIC FUSION" banner image dynamically scaled without cropping.
- **ADMIT ONE • ENTRY PASS** header in golden neon typography.
- **Attendee Details Card**:
  - Name
  - Branch & Year
  - Phone Number
  - Transaction ID
  - UTR Number
- **Payment Verified ✓** badge (neon green) with UTR reference.
- **Pass Serial Number** (`FP26-XXXXXX`) deterministically generated from payment credentials.
- **Non-transferable entry policy** footer notice.
- **Export formats**: Both **PNG** (high-res 300 DPI image) and **PDF** (printable A5 document).

---

## 🔐 Email & Gmail SMTP Configuration

To send passes via Gmail:

1. Enable **2-Step Verification** on your Google Account:  
   👉 [Google Account Security](https://myaccount.google.com/security)
2. Search for **"App passwords"**.
3. Create a new App Password (name it e.g. `Event Pass Generator`).
4. Copy the **16-character password** (e.g. `ysfm mwgg hvke jvid`).
5. In the GUI (or `DEFAULT` in `gui_app.py` / `main.py`):
   - **Host:** `smtp.gmail.com`
   - **Port:** `587`
   - **Your Email:** `your_email@gmail.com`
   - **App Password:** `your_16_char_password`
6. Uncheck **DRY RUN** when ready to deliver live emails.

---

## 📧 Email Template

Each attendee receives a branded HTML email containing:
- Personalized greeting and event invitation
- Event date, venue, time, and dress code reminder
- Payment verification confirmation
- Attached **PNG image pass** & **PDF document pass**

---

## 🛠️ Requirements & Libraries

- **Python 3.10+**
- `pandas` — Excel parsing & table data handling
- `openpyxl` — Reading `.xlsx` Google Forms exports
- `Pillow` — High-resolution pass image rendering & canvas layout
- `reportlab` — PDF pass generation & layout
