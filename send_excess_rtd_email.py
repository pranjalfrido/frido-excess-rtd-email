"""
Frido Excess RTD Report — Email Sender (Microsoft Graph API)
Generates the Excess RTD Excel report and emails it via Outlook/M365.

Sender : reports@myfrido.com
Usage  : python send_excess_rtd_email.py
"""

import base64
import json
import os
from datetime import datetime
from pathlib import Path

import msal
import requests

from generate_excess_rtd_report import main as generate_report

# ── Microsoft 365 OAuth credentials ──────────────────────────────────────────
CLIENT_ID     = os.environ["AZURE_CLIENT_ID"]
TENANT_ID     = os.environ["AZURE_TENANT_ID"]
CLIENT_SECRET = os.environ["AZURE_CLIENT_SECRET"]

SENDER_EMAIL  = "reports@myfrido.com"

TO_EMAILS = [
    "reports@myfrido.com",
]

CC_EMAILS = [
    "sagar.k@myfrido.com",
    "tushar.swami@myfrido.com",
    "mahiryadav123@gmail.com",
    "Nawaz.p@myfrido.com",
    "priyanka.c@myfrido.com",
    "jaydeep.r@myfrido.com",
    "Sayball.k@myfrido.com",
    "suchit.k@myfrido.com",
    "savio.a@myfrido.com",
    "ashikesh.n@myfrido.com",
    "abhishek.v@myfrido.com",
    "Ipshit.k@myfrido.com",
    "mohammad.s@myfrido.com",
    "pratik.m@myfrido.com",
    "nilesh.j@myfrido.com",
    "arif@myfrido.com",
    "pravin.k@myfrido.com",
    "navnath.k@myfrido.com",
    "kunal.Kumbhar@myfrido.com",
    "pratik.h@myfrido.com",
    "ravi.s@myfrido.com",
    "suraj.s@myfrido.com",
    "tushar.g@myfrido.com",
    "yash.p@myfrido.com",
    "yash.s@myfrido.com",
    "pranjal.t@myfrido.com",
    "hemant.k@myfrido.com",
    "akash.d@myfrido.com",
    "gaurav.k@myfrido.com",
    "nikhil.c@myfrido.com",
    "Syed.h@myfrido.com",
    "Krishna.kadam@myfrido.com",
    "Yogesh.t@myfrido.com",
    "Siddhant.n@myfrido.com",
]

GRAPH_SCOPE    = ["https://graph.microsoft.com/.default"]
GRAPH_SEND_URL = f"https://graph.microsoft.com/v1.0/users/{SENDER_EMAIL}/sendMail"

# ── Auth ──────────────────────────────────────────────────────────────────────

def get_access_token():
    app = msal.ConfidentialClientApplication(
        CLIENT_ID,
        authority=f"https://login.microsoftonline.com/{TENANT_ID}",
        client_credential=CLIENT_SECRET,
    )
    result = app.acquire_token_for_client(scopes=GRAPH_SCOPE)
    if "access_token" not in result:
        raise RuntimeError(f"Failed to get token: {result.get('error_description', result)}")
    return result["access_token"]

# ── Email body ────────────────────────────────────────────────────────────────

def build_top10_subcat_html(detail_rows):
    """Aggregate by sub_category, return top 10 by vol_consumed_rtd as HTML rows."""
    from collections import defaultdict
    agg = defaultdict(lambda: {
        "excess_rtd": 0, "rtd_invt": 0, "vol_consumed": 0, "skus": set(),
        "avg_sale_sum": 0, "avg_sale_count": 0, "rtd_doi_sum": 0, "rtd_doi_count": 0,
    })
    for r in detail_rows:
        sc = r.get("sub_category") or "—"
        agg[sc]["excess_rtd"]     += r.get("excess_rtd_inv", 0)
        agg[sc]["rtd_invt"]       += r.get("rtd_invt", 0)
        agg[sc]["vol_consumed"]   += r.get("vol_consumed_rtd", 0)
        agg[sc]["skus"].add(r.get("product_id", ""))
        avg = r.get("avg_sale", 0) or 0
        if avg > 0:
            agg[sc]["avg_sale_sum"]   += avg
            agg[sc]["avg_sale_count"] += 1
        rdoi = r.get("rtd_doi", 0) or 0
        if rdoi > 0:
            agg[sc]["rtd_doi_sum"]   += rdoi
            agg[sc]["rtd_doi_count"] += 1

    top10 = sorted(agg.items(), key=lambda x: x[1]["vol_consumed"], reverse=True)[:10]
    rows_html = ""
    for i, (sc, d) in enumerate(top10):
        bg = "#f7fafd" if i % 2 == 0 else "#ffffff"
        avg_sale = round(d["avg_sale_sum"] / d["avg_sale_count"], 1) if d["avg_sale_count"] else 0
        rtd_doi  = round(d["rtd_doi_sum"]  / d["rtd_doi_count"])     if d["rtd_doi_count"]  else 0
        rows_html += f"""
          <tr style="background:{bg};">
            <td style="padding:9px 10px; border-bottom:1px solid #e8edf2; color:#1A3A5C; font-weight:600;">{sc}</td>
            <td style="padding:9px 10px; border-bottom:1px solid #e8edf2; text-align:center; color:#444;">{len(d['skus'])}</td>
            <td style="padding:9px 10px; border-bottom:1px solid #e8edf2; text-align:right; color:#333;">{int(d['rtd_invt']):,}</td>
            <td style="padding:9px 10px; border-bottom:1px solid #e8edf2; text-align:right; color:#333;">{avg_sale:,.1f}</td>
            <td style="padding:9px 10px; border-bottom:1px solid #e8edf2; text-align:center; color:#333;">{rtd_doi}</td>
            <td style="padding:9px 10px; border-bottom:1px solid #e8edf2; text-align:right; color:#e07000; font-weight:700;">{int(d['excess_rtd']):,}</td>
          </tr>"""
    return rows_html


def build_email_body(report_date_str, stats):
    total_skus   = stats.get("sku_count", "—")
    total_rows   = stats.get("row_count", "—")
    as_of        = stats.get("as_of", "")
    detail_rows  = stats.get("detail_rows", [])
    top10_html   = build_top10_subcat_html(detail_rows)

    return f"""
<html>
<body style="margin:0; padding:0; background-color:#f4f6f8; font-family:'Segoe UI', Arial, sans-serif;">

  <div style="max-width:640px; margin:30px auto; background:#ffffff; border-radius:8px; overflow:hidden; box-shadow:0 2px 8px rgba(0,0,0,0.08);">

    <!-- Header banner -->
    <div style="background:#1A3A5C; padding:24px 32px;">
      <div style="font-size:11px; color:#8aafd4; letter-spacing:2px; text-transform:uppercase; margin-bottom:4px;">Inventory Report</div>
      <div style="font-size:22px; font-weight:700; color:#ffffff;">Excess RTD Report</div>
      <div style="font-size:13px; color:#a8c4e0; margin-top:4px;">{report_date_str} &nbsp;·&nbsp; Regular FCs only &nbsp;·&nbsp; RTD DOI &gt; 15 days</div>
    </div>

    <!-- Body -->
    <div style="padding:28px 32px;">

      <p style="margin:0 0 20px; font-size:14px; color:#333;">Hi Team,</p>
      <p style="margin:0 0 24px; font-size:14px; color:#444; line-height:1.6;">
        Please find attached the <strong style="color:#1A3A5C;">Excess RTD Inventory Report</strong> for <strong>{report_date_str}</strong>.<br>
        This report highlights all Live SKUs where RTD inventory covers more than <strong>15 days</strong> of sales.
      </p>

      <!-- Top 10 table -->
      <div style="font-size:13px; font-weight:700; color:#1A3A5C; margin-bottom:4px; text-transform:uppercase; letter-spacing:1px;">
        Top 10 Sub-Categories &nbsp;·&nbsp; Excess RTD Inventory
      </div>
      <div style="font-size:11px; color:#888; margin-bottom:10px; font-style:italic;">Sorted by Volume Consumption (Vol. consumed by RTD in GMs)</div>
      <table style="width:100%; border-collapse:collapse; font-size:13px; white-space:nowrap;">
        <thead>
          <tr style="background:#1A3A5C; color:#ffffff; white-space:nowrap;">
            <th style="padding:9px 14px; text-align:left; font-weight:600; font-size:12px;">Sub-Category</th>
            <th style="padding:9px 14px; text-align:center; font-weight:600; font-size:12px;">Variants</th>
            <th style="padding:9px 14px; text-align:right; font-weight:600; font-size:12px;">Total RTD Invt</th>
            <th style="padding:9px 14px; text-align:right; font-weight:600; font-size:12px;">Avg Sale</th>
            <th style="padding:9px 14px; text-align:center; font-weight:600; font-size:12px;">RTD DOI</th>
            <th style="padding:9px 14px; text-align:right; font-weight:600; font-size:12px;">Excess RTD Inv</th>
          </tr>
        </thead>
        <tbody>
          {top10_html}
        </tbody>
      </table>

      <!-- Footer note -->
      <p style="margin:20px 0 0; font-size:11px; color:#999;">
        Data as of: {as_of.replace('T', ' ').replace('.000Z','').replace('Z','')} UTC &nbsp;·&nbsp;
        Excel contains Summary tab + 7 warehouse tabs (PNQ, GGN, BLR, MUM, KOL, HYD, CHN)
      </p>

    </div>

    <!-- Footer -->
    <div style="background:#f0f4f8; padding:16px 32px; border-top:1px solid #e0e6ed;">
      <p style="margin:0; font-size:12px; color:#666;">
        <strong style="color:#1A3A5C;">Data Analytics Team</strong> &nbsp;·&nbsp; Frido &nbsp;·&nbsp;
        <span style="color:#999;">This is an automated report</span>
      </p>
    </div>

  </div>

</body>
</html>
""".strip()

# ── Send via Microsoft Graph ──────────────────────────────────────────────────

def send_email(report_path: str, stats: dict):
    report_date_str = datetime.now().strftime("%d %b %Y")
    subject         = f"Frido Excess RTD Report - {report_date_str}"

    path = Path(report_path)
    with open(path, "rb") as f:
        attachment_b64 = base64.b64encode(f.read()).decode("utf-8")

    payload = {
        "message": {
            "subject": subject,
            "body": {
                "contentType": "HTML",
                "content": build_email_body(report_date_str, stats),
            },
            "toRecipients": [
                {"emailAddress": {"address": email}} for email in TO_EMAILS
            ],
            "ccRecipients": [
                {"emailAddress": {"address": email}} for email in CC_EMAILS
            ] if CC_EMAILS else [],
            "attachments": [
                {
                    "@odata.type": "#microsoft.graph.fileAttachment",
                    "name":        path.name,
                    "contentType": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    "contentBytes": attachment_b64,
                }
            ],
        },
        "saveToSentItems": True,
    }

    print("\nAcquiring Microsoft 365 token...")
    token = get_access_token()

    print(f"Sending email to: {', '.join(TO_EMAILS)}")
    if CC_EMAILS:
        print(f"CC: {', '.join(CC_EMAILS)}")

    response = requests.post(
        GRAPH_SEND_URL,
        headers={
            "Authorization": f"Bearer {token}",
            "Content-Type":  "application/json",
        },
        data=json.dumps(payload),
    )

    if response.status_code == 202:
        print("Email sent successfully!")
    else:
        raise RuntimeError(
            f"Graph API error {response.status_code}: {response.text}"
        )

# ── Main ──────────────────────────────────────────────────────────────────────

def main():
    report_path, stats = generate_report()

    if report_path is None:
        print("No report generated — email not sent.")
        return

    send_email(str(report_path), stats)

if __name__ == "__main__":
    main()
