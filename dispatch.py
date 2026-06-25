"""
Sends the monthly email digest with the Excel report attached.
Uses smtplib so it works with any SMTP server (Gmail, Outlook, corporate).

Set credentials in .env:
    EMAIL_FROM=you@company.com
    EMAIL_TO=cfo@company.com,finance@company.com
    SMTP_HOST=smtp.gmail.com
    SMTP_PORT=587
    SMTP_USER=you@company.com
    SMTP_PASSWORD=your_app_password

If EMAIL_TO is not set, the digest HTML is saved to output/ instead of sent.
This makes the module useful even without SMTP credentials configured.
"""

import os
import smtplib
import logging
from datetime import date
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from pathlib import Path
import pandas as pd

OUT = Path(__file__).parent / "output"
log = logging.getLogger("dispatch")


def _build_html(kpis: dict, pnl: pd.DataFrame) -> str:
    last3 = pnl.tail(3)
    rows = "".join(
        f"<tr style='background:{'#f0f9ff' if i%2==0 else '#fff'}'>"
        f"<td style='padding:7px 14px;border-bottom:1px solid #e2e8f0'>"
        f"{r['month'].strftime('%b %Y')}</td>"
        f"<td style='padding:7px 14px;border-bottom:1px solid #e2e8f0;"
        f"text-align:right'>${r['revenue']:,.0f}</td>"
        f"<td style='padding:7px 14px;border-bottom:1px solid #e2e8f0;"
        f"text-align:right'>${r['ebitda']:,.0f}</td>"
        f"<td style='padding:7px 14px;border-bottom:1px solid #e2e8f0;"
        f"text-align:right'>{r['ebitda_margin']:.1f}%</td>"
        f"</tr>"
        for i, (_, r) in enumerate(last3.iterrows())
    )

    return f"""
<div style="font-family:Calibri,Arial,sans-serif;max-width:640px;
            border:1px solid #e2e8f0;border-radius:10px;overflow:hidden">
  <div style="background:#1e3a5f;padding:18px 24px">
    <h2 style="color:#fff;margin:0;font-size:17px;font-weight:600">
      Monthly Finance Report — {date.today().strftime('%B %Y')}
    </h2>
    <p style="color:#93c5fd;margin:4px 0 0;font-size:12px">
      Automated report · generated {date.today().isoformat()}
    </p>
  </div>

  <div style="padding:18px 24px;background:#f8fafc">
    <table style="width:100%;border-collapse:collapse;font-size:13px">
      <tr>
        <td style="padding:10px 8px;background:#fff;border-radius:7px;
                   text-align:center;border:1px solid #e2e8f0">
          <div style="font-size:22px;font-weight:700;color:#1e3a5f">
            ${kpis['ytd_revenue']:,.0f}</div>
          <div style="color:#64748b;font-size:11px;margin-top:3px">YTD Revenue</div>
        </td>
        <td style="width:8px"></td>
        <td style="padding:10px 8px;background:#fff;border-radius:7px;
                   text-align:center;border:1px solid #e2e8f0">
          <div style="font-size:22px;font-weight:700;color:#1e3a5f">
            ${kpis['ytd_ebitda']:,.0f}</div>
          <div style="color:#64748b;font-size:11px;margin-top:3px">YTD EBITDA</div>
        </td>
        <td style="width:8px"></td>
        <td style="padding:10px 8px;background:#fff;border-radius:7px;
                   text-align:center;border:1px solid #e2e8f0">
          <div style="font-size:22px;font-weight:700;
                      color:{'#16a34a' if kpis['avg_ebitda_margin']>0 else '#dc2626'}">
            {kpis['avg_ebitda_margin']:.1f}%</div>
          <div style="color:#64748b;font-size:11px;margin-top:3px">Avg EBITDA Margin</div>
        </td>
        <td style="width:8px"></td>
        <td style="padding:10px 8px;background:#fff;border-radius:7px;
                   text-align:center;border:1px solid #e2e8f0">
          <div style="font-size:22px;font-weight:700;
                      color:{'#16a34a' if kpis['revenue_growth']>0 else '#dc2626'}">
            {kpis['revenue_growth']:+.1f}%</div>
          <div style="color:#64748b;font-size:11px;margin-top:3px">Revenue Growth</div>
        </td>
      </tr>
    </table>
  </div>

  <table style="width:100%;border-collapse:collapse;font-size:13px">
    <tr style="background:#1e3a5f;color:#fff">
      <th style="padding:9px 14px;text-align:left;font-weight:600">Month</th>
      <th style="padding:9px 14px;text-align:right;font-weight:600">Revenue</th>
      <th style="padding:9px 14px;text-align:right;font-weight:600">EBITDA</th>
      <th style="padding:9px 14px;text-align:right;font-weight:600">Margin</th>
    </tr>
    {rows}
  </table>

  <div style="padding:12px 24px;background:#f8fafc;
              border-top:1px solid #e2e8f0;text-align:center">
    <p style="color:#94a3b8;font-size:11px;margin:0">
      Full report attached. This email was generated automatically.
    </p>
  </div>
</div>"""


def send_digest(kpis: dict, pnl: pd.DataFrame, report_path: Path):
    html = _build_html(kpis, pnl)

    # always save the digest HTML locally
    digest_path = OUT / f"email_digest_{date.today().isoformat()}.html"
    digest_path.write_text(html)
    log.info(f"digest saved -> {digest_path.name}")

    recipients = os.getenv("EMAIL_TO", "")
    if not recipients:
        log.info("EMAIL_TO not set - digest saved locally only (no email sent)")
        return

    msg = MIMEMultipart("alternative")
    msg["Subject"] = f"Monthly Finance Report - {date.today().strftime('%B %Y')}"
    msg["From"]    = os.getenv("EMAIL_FROM", "noreply@example.com")
    msg["To"]      = recipients

    msg.attach(MIMEText(html, "html"))

    # attach the Excel report
    with open(report_path, "rb") as f:
        part = MIMEBase("application", "octet-stream")
        part.set_payload(f.read())
    encoders.encode_base64(part)
    part.add_header("Content-Disposition",
                    f"attachment; filename={report_path.name}")
    msg.attach(part)

    try:
        with smtplib.SMTP(os.getenv("SMTP_HOST", "smtp.gmail.com"),
                          int(os.getenv("SMTP_PORT", 587))) as srv:
            srv.starttls()
            srv.login(os.getenv("SMTP_USER", ""),
                      os.getenv("SMTP_PASSWORD", ""))
            srv.send_message(msg)
        log.info(f"email sent to {recipients}")
    except Exception as e:
        log.error(f"email failed (report still saved locally): {e}")
