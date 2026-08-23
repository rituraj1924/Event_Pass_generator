"""
email_distributor.py
====================
SMTP email client for sending personalised event pass emails.

Supports:
  - TLS-encrypted SMTP (Gmail and other providers)
  - HTML + plain-text multipart email body
  - PDF and PNG file attachments
  - Custom sender display name
  - Dry-run mode (generates email structure but does NOT send)
"""

from __future__ import annotations

import smtplib
import ssl
from email import encoders
from email.mime.base import MIMEBase
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from pathlib import Path


# ---------------------------------------------------------------------------
# HTML email template
# ---------------------------------------------------------------------------
_HTML_TEMPLATE = """\
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8"/>
<meta name="viewport" content="width=device-width, initial-scale=1.0"/>
<style>
  body {{ margin:0; padding:0; background:#0a0a1e; font-family: Arial, sans-serif; color:#e0e0f0; }}
  .wrapper {{ max-width:600px; margin:0 auto; background:#12123a; border-radius:16px;
             overflow:hidden; border:1px solid #5a2fa0; }}
  .header {{ background:linear-gradient(135deg,#5a2fa0,#00d4ff); padding:40px 30px; text-align:center; }}
  .header h1 {{ margin:0; font-size:32px; color:#fff; letter-spacing:2px; text-shadow:0 0 20px #8a2be2; }}
  .header p  {{ margin:8px 0 0; color:#cce7ff; font-size:14px; }}
  .body {{ padding:32px 30px; }}
  .body h2 {{ color:#00d4ff; margin-top:0; }}
  .body p  {{ line-height:1.7; color:#c8c8e8; }}
  .info-card {{ background:#1a1a4a; border-radius:12px; padding:20px 24px; margin:24px 0;
               border-left:4px solid #8a2be2; }}
  .info-card table {{ width:100%; border-collapse:collapse; }}
  .info-card td {{ padding:8px 4px; font-size:14px; }}
  .info-card td:first-child {{ color:#00d4ff; font-weight:bold; width:140px; }}
  .info-card td:last-child  {{ color:#e0e0f0; }}
  .badge {{ display:inline-block; background:#0a3d1a; border:2px solid #39ff14;
            border-radius:8px; padding:10px 18px; margin:16px 0; }}
  .badge span {{ color:#39ff14; font-weight:bold; font-size:16px; }}
  .cta {{ text-align:center; margin:28px 0; }}
  .cta a {{ background:linear-gradient(135deg,#8a2be2,#00d4ff); color:#fff; text-decoration:none;
            padding:14px 36px; border-radius:30px; font-size:16px; font-weight:bold;
            letter-spacing:1px; }}
  .note {{ background:#1e1e50; border-radius:8px; padding:16px; font-size:13px;
           color:#9090b8; border:1px solid #3a3a70; }}
  .footer {{ background:#0a0a2a; padding:20px 30px; text-align:center;
             color:#505080; font-size:12px; border-top:1px solid #2a2a50; }}
</style>
</head>
<body>
<div class="wrapper">
  <div class="header">
    <h1>🎉 {event_name}</h1>
    <p>Your official entry pass is attached below</p>
  </div>
  <div class="body">
    <h2>Hey {first_name}! 👋</h2>
    <p>
      We are absolutely thrilled to have you at <strong>{event_name}</strong>!
      Your registration has been confirmed and your personalised entry pass is
      attached to this email. Please carry it (digital or printed) at the event.
    </p>

    <div class="info-card">
      <table>
        <tr><td>📅 Date</td>     <td>{event_date}</td></tr>
        <tr><td>📍 Venue</td>    <td>{event_venue}</td></tr>
        <tr><td>👗 Dress Code</td><td>{dress_code}</td></tr>
        <tr><td>🏷 Pass Serial</td><td>{serial}</td></tr>
        <tr><td>📋 Enrollment</td><td>{enrollment_number}</td></tr>
      </table>
    </div>

    <div class="badge">
      <span>✓ Payment Verified — UTR: {utr_number}</span>
    </div>

    <p>
      Show the QR code on your pass at the entrance gate for a quick, seamless check-in.
      Gates open at <strong>{gates_open}</strong> — don't be late!
    </p>

    <div class="note">
      <strong>⚠️ Note:</strong> This pass is non-transferable and strictly for registered
      attendees only. Please carry a valid college ID along with this pass.
    </div>
  </div>
  <div class="footer">
    <p>Questions? Reach out to the event committee.<br/>
    This is an auto-generated email — please do not reply directly.</p>
    <p style="margin-top:8px; color:#3a3a60;">
      {event_name} &nbsp;|&nbsp; {event_date}
    </p>
  </div>
</div>
</body>
</html>
"""

_PLAIN_TEMPLATE = """\
Hi {first_name},

Your entry pass for {event_name} is attached to this email!

Event Details:
  Date:       {event_date}
  Venue:      {event_venue}
  Dress Code: {dress_code}
  Gates Open: {gates_open}

Pass Details:
  Pass Serial:      {serial}
  Enrollment No.:   {enrollment_number}
  Payment Verified: UTR {utr_number}

Please present your QR code at the entrance gate.
Carry a valid college ID as well.

See you there! 🎉

– {event_name} Team
"""


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def send_pass_email(
    *,
    smtp_host: str,
    smtp_port: int,
    sender_email: str,
    sender_password: str,
    sender_name: str,
    recipient_email: str,
    recipient_name: str,
    enrollment_number: str,
    utr_number: str,
    serial: str,
    event_name: str,
    event_date: str,
    event_venue: str,
    dress_code: str,
    gates_open: str,
    pass_png_path: Path | str,
    pass_pdf_path: Path | str | None = None,
    dry_run: bool = False,
) -> None:
    """
    Compose and send a personalised event pass email.

    Parameters
    ----------
    dry_run : bool
        When True the email is built and validated but NOT sent.
        Set to False (and provide real credentials) to deliver.

    Raises
    ------
    Exception
        Any SMTP or file IO error — caller should catch and log.
    """
    first_name = recipient_name.strip().split()[0] if recipient_name.strip() else recipient_name

    subject = f"Your {event_name} Pass – {recipient_name}"

    html_body = _HTML_TEMPLATE.format(
        event_name=event_name,
        event_date=event_date,
        event_venue=event_venue,
        dress_code=dress_code,
        gates_open=gates_open,
        serial=serial,
        enrollment_number=enrollment_number,
        utr_number=utr_number,
        first_name=first_name,
    )
    plain_body = _PLAIN_TEMPLATE.format(
        event_name=event_name,
        event_date=event_date,
        event_venue=event_venue,
        dress_code=dress_code,
        gates_open=gates_open,
        serial=serial,
        enrollment_number=enrollment_number,
        utr_number=utr_number,
        first_name=first_name,
    )

    # Build message
    msg = MIMEMultipart("alternative")
    msg["Subject"] = subject
    msg["From"]    = f"{sender_name} <{sender_email}>"
    msg["To"]      = recipient_email

    msg.attach(MIMEText(plain_body, "plain"))
    msg.attach(MIMEText(html_body,  "html"))

    # Attach PNG pass
    pass_png_path = Path(pass_png_path)
    if pass_png_path.exists():
        _attach_file(msg, pass_png_path, "image/png")

    # Attach PDF pass (optional)
    if pass_pdf_path:
        pass_pdf_path = Path(pass_pdf_path)
        if pass_pdf_path.exists():
            _attach_file(msg, pass_pdf_path, "application/pdf")

    if dry_run:
        return  # Stop here — no actual sending

    # Establish TLS connection and send
    context = ssl.create_default_context()
    with smtplib.SMTP(smtp_host, smtp_port, timeout=30) as server:
        server.ehlo()
        server.starttls(context=context)
        server.login(sender_email.strip(), sender_password.replace(" ", "").strip())
        server.sendmail(sender_email.strip(), recipient_email.strip(), msg.as_string())


def _attach_file(msg: MIMEMultipart, file_path: Path, mime_type: str) -> None:
    """Attach a file to a MIMEMultipart message."""
    main_type, sub_type = mime_type.split("/", 1)
    part = MIMEBase(main_type, sub_type)
    with open(file_path, "rb") as fh:
        part.set_payload(fh.read())
    encoders.encode_base64(part)
    part.add_header(
        "Content-Disposition",
        "attachment",
        filename=file_path.name,
    )
    msg.attach(part)
