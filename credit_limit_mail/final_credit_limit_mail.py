# -*- coding: utf-8 -*-
"""
Created on Thu Oct  9 13:31:27 2025

@author: Shishir
"""

#!/usr/bin/env python3
# -*- coding: utf-8 -*-

"""
credit_mailer_html_live.py
--------------------------
LIVE-only mailer: pulls customers below 25% credit availability and sends
a polite HTML email (with bold highlights) to each customer's email.

- HTML + plain-text multipart messages
- Optional CC list (e.g., your credit-control inbox)
- Saves a CSV of all targeted customers to output/credit/

Test/prod is set by CREDIT_MODE in .env. In test mode NOTHING reaches a customer or
sales person: every mail goes only to CREDIT_TEST_TO (no CC), the subject shows who it
would have gone to, and at most CREDIT_TEST_MAX mails are sent.
"""

import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import config  # shared settings (.env at repo root)

import time
import csv
from email.message import EmailMessage
from datetime import datetime
from typing import List, Dict

# ======================= CONFIG (Oracle/SMTP/recipients come from .env) =======================
JOB = "credit"

CONFIG = {
    # ---- Filters / thresholds ----
    "CITY_FILTER": config.env("CREDIT_CITY_FILTER", ""),                       # hp.city LIKE %CITY_FILTER%
    "CREDIT_LIMIT_MIN": int(config.env("CREDIT_LIMIT_MIN", "500000")),         # only customers with credit_limit > this
    "RATE_LIMIT_PER_MIN": int(config.env("CREDIT_RATE_LIMIT_PER_MIN", "120")), # throttle emails per minute (0 to disable)

    "REPLY_TO": config.env("CREDIT_REPLY_TO") or config.SMTP_FROM,
}

TEST_MODE = not config.is_prod(JOB)
TEST_TO = config.test_recipients(JOB) if TEST_MODE else []
TEST_MAX = int(config.env("CREDIT_TEST_MAX", "3"))     # max mails sent in test mode
FIXED_CC = config.prod_recipients(JOB)[1]              # CREDIT_CC, added to every prod mail
# ===================== END CONFIG =====================

# ----------------------- SQL -----------------------
SQL = """
WITH
credit_q AS (
  SELECT
      hca.cust_account_id                           AS customer_account_id,
      hca.account_number                            AS customer_code,
      hp.party_name                                 AS customer_name,
      hcpa.overall_credit_limit                     AS credit_limit,
      hcp.standard_terms                            AS term_id,
      (SELECT MAX(NVL(rtl.due_days, 0))
         FROM apps.ra_terms_lines rtl
        WHERE rtl.term_id = hcp.standard_terms)     AS pay_terms_days,
      hp.party_id
  FROM  apps.hz_customer_profiles      hcp
        JOIN apps.hz_cust_profile_amts hcpa ON hcpa.cust_account_profile_id = hcp.cust_account_profile_id
        JOIN apps.hz_cust_accounts     hca  ON hca.cust_account_id = hcp.cust_account_id
        JOIN apps.hz_parties           hp   ON hp.party_id = hca.party_id
  WHERE hca.status = 'A'
    AND hcp.site_use_id IS NULL
    AND hcp.standard_terms IS NOT NULL
    AND hp.city LIKE '%' || :city || '%'
),

overdue_q AS (
  SELECT
      apsa.customer_id                                  AS customer_account_id,
      SUM(NVL(apsa.amount_due_remaining, 0))            AS overdue_amount,
      COUNT(*)                                          AS overdue_invoices
  FROM apps.ar_payment_schedules_all apsa
  WHERE apsa.status = 'OP'
    AND apsa.class <> 'PMT'
  GROUP BY apsa.customer_id
),

unapplied_q AS (
  SELECT
      apsa.customer_id                                  AS customer_account_id,
      SUM(ABS(apsa.amount_due_remaining))              AS unapplied_amount
  FROM apps.ar_payment_schedules_all apsa
  WHERE apsa.status = 'OP'
    AND apsa.class = 'PMT'
  GROUP BY apsa.customer_id
),

email_q AS (
  SELECT
      hca.cust_account_id                              AS customer_account_id,
      hca.global_attribute1                            AS customer_email,
      papf.email_address                               AS sales_person_email
  FROM apps.hz_cust_accounts hca,
       apps.per_all_people_f papf
  WHERE hca.status = 'A'
    AND papf.full_name = hca.attribute10
)

SELECT
    k.customer_account_id,
    customer_code,
    k.customer_name,
    0.75 * NVL(k.credit_limit, 0)                      AS credit_limit,
    NVL(k.pay_terms_days, 0)                           AS pay_terms_days,
    NVL(o.overdue_amount,   0)                         AS accounted_os_balance,
    NVL(u.unapplied_amount, 0)                         AS unapplied_amount,
    ( NVL(o.overdue_amount, 0) - NVL(u.unapplied_amount, 0) ) AS net_os_balance,
    ( 0.75 * NVL(k.credit_limit, 0)
      - NVL(o.overdue_amount, 0)
      + NVL(u.unapplied_amount, 0) )                   AS credit_available,
    CASE
      WHEN NVL(k.credit_limit, 0) > 0 THEN
        ROUND(
          ( 0.75 * NVL(k.credit_limit, 0)
            - NVL(o.overdue_amount, 0)
            + NVL(u.unapplied_amount, 0)
          )
          / (0.75 * NVL(k.credit_limit, 0)) * 100,
          2
        )
      ELSE 0
    END AS credit_available_pct,
    CASE
      WHEN NVL(k.credit_limit, 0) > 0
          AND (NVL(k.credit_limit, 0)
                - NVL(o.overdue_amount, 0)
                + NVL(u.unapplied_amount, 0))
              <= 0.25 * (NVL(k.credit_limit, 0))
      THEN 'Yes'
      ELSE 'No'
    END AS old_below_25pct,
    CASE
      WHEN 0.75 * NVL(k.credit_limit, 0) > 0
          AND (0.75 * NVL(k.credit_limit, 0)
                - NVL(o.overdue_amount, 0)
                + NVL(u.unapplied_amount, 0))
              <= 0.25 * (0.75 * NVL(k.credit_limit, 0))
      THEN 'Yes'
      ELSE 'No'
    END AS below_25pct,
    e.customer_email,
    e.sales_person_email
FROM credit_q k
LEFT JOIN overdue_q    o  ON o.customer_account_id = k.customer_account_id
LEFT JOIN unapplied_q  u  ON u.customer_account_id = k.customer_account_id
LEFT JOIN email_q      e  ON e.customer_account_id = k.customer_account_id
WHERE 0.75 * NVL(k.credit_limit, 0) > :min_limit
ORDER BY k.customer_name
"""

SUBJECT = "Credit limit status | RDC Concrete (India) Ltd."

# --------- Plain-text (fallback) ----------
PLAINTEXT_TEMPLATE = (
    "Dear {name},\n\n"
    "We wish to inform you that your credit limit with RDC Concrete (India) Ltd. has been utilized.\n\n"
    "Kindly clear the outstanding dues at the earliest to enable further supplies.\n\n"
    "Account summary:\n"
    " • Credit limit: ₹{credit_limit:,.2f}\n"
    " • Current Outstanding: ₹{net_os_balance:,.2f}\n"
    " • Credit available: ₹{credit_available:,.2f} ({credit_available_pct:.2f}%)\n\n"
    " • Overdue Amount: ₹{over_due_amount:,.2f}\n\n"
    "If you have already made the payment, please share details with our sales representative.\n\n"
    "Regards,\n"
    "Credit Control Team\n"
    "RDC Concrete (India) Ltd."
)

# --------- HTML body (with bold) ----------
HTML_TEMPLATE = """
<html>
  <body style="font-family: Arial, sans-serif; font-size:14px; line-height:1.5; color:#222;">
    <p>Dear {name},</p>

    <p>We wish to inform you that your credit limit with <strong>RDC Concrete (India) Ltd.</strong> has been utilized.<br/>
       Kindly clear the outstanding dues at the earliest to enable further supplies.</p>

    <p style="margin-bottom:4px;"><strong>Account summary</strong></p>
    <table cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse;">
      <tr><td style="padding:2px 8px 2px 0;"><strong>Credit limit:</strong></td><td>₹{credit_limit:,.2f}</td></tr>
      <tr><td style="padding:2px 8px 2px 0;"><strong>Current Outstanding:</strong></td><td>₹{net_os_balance:,.2f}</td></tr>
      <tr><td style="padding:2px 8px 2px 0;"><strong>Credit available:</strong></td><td>₹{credit_available:,.2f} ({credit_available_pct:.2f}%)</td></tr>
      <br>
      <br>
      <tr><td style="padding:2px 8px 2px 0;"><strong>Overdue Amount:</strong></td><td>₹{over_due_amount:,.2f}</td></tr>
    </table>

    <p>If you have already made the payment, please share details with our sales representative.</p>

    <p>Regards,<br/>
    Credit Control Team<br/>
    RDC Concrete (India) Ltd.</p>
  </body>
</html>
"""

# -------------------- Utilities --------------------
def _as_list(val) -> List[str]:
    if not val:
        return []
    if isinstance(val, list):
        return [x.strip() for x in val if x and x.strip()]
    return [x.strip() for x in str(val).replace(",", ";").split(";") if x.strip()]

def _fmt_data(row: Dict) -> Dict:
    """Map and coerce values safely for templates."""
    return {
        "name": row.get("customer_name") or "Customer",
        "credit_limit": float(row.get("credit_limit") or 0),
        "over_due_amount": float(row.get("accounted_os_balance") or 0),
        "net_os_balance": float(row.get("net_os_balance") or 0),
        "credit_available": float(row.get("credit_available") or 0),
        "credit_available_pct": float(row.get("credit_available_pct") or 0),
    }

# -------------------- DB fetch --------------------
def fetch_rows() -> List[Dict]:
    conn = config.oracle_connect()
    try:
        cur = conn.cursor()
        cur.execute(SQL, {"city": CONFIG["CITY_FILTER"], "min_limit": CONFIG["CREDIT_LIMIT_MIN"]})
        cols = [d[0].lower() for d in cur.description]
        rows = [dict(zip(cols, r)) for r in cur.fetchall()]
        # Eligible: has email and below 25%
        return [r for r in rows if (r.get("customer_email") and str(r.get("below_25pct")).upper() == "YES")]
    finally:
        conn.close()

# -------------------- Mail helpers --------------------
def build_message(to_addr: str, row: Dict, subject: str = SUBJECT, cc: List[str] = None) -> EmailMessage:
    data = _fmt_data(row)

    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = config.SMTP_FROM
    msg["To"] = to_addr
    if cc:
        msg["Cc"] = ", ".join(cc)
    if CONFIG.get("REPLY_TO"):
        msg["Reply-To"] = CONFIG["REPLY_TO"]

    # Plain first, then HTML alternative
    msg.set_content(PLAINTEXT_TEMPLATE.format(**data))
    msg.add_alternative(HTML_TEMPLATE.format(**data), subtype="html")
    return msg

# def send_messages(msgs: List[EmailMessage]):
#     ctx = ssl.create_default_context()    
#     with smtplib.SMTP(CONFIG["SMTP_HOST"], CONFIG["SMTP_PORT"]) as server:
#         server.starttls(context=ctx)
#         if CONFIG.get("SMTP_USER"):
#             server.login(CONFIG["SMTP_USER"], CONFIG["SMTP_PASS"])
#         sent = 0
#         window_start = time.time()
#         limit = int(CONFIG.get("RATE_LIMIT_PER_MIN", 0) or 0)
#         for m in msgs:
#             server.send_message(m)
#             sent += 1
#             if limit > 0 and sent % limit == 0:
#                 elapsed = time.time() - window_start
#                 sleep_for = max(0, 60 - elapsed)
#                 if sleep_for > 0:
#                     time.sleep(sleep_for)
#                 window_start = time.time()
def send_messages(msgs: List[EmailMessage]):
    with config.smtp_server() as server:
        sent = 0
        window_start = time.time()
        limit = int(CONFIG.get("RATE_LIMIT_PER_MIN", 0) or 0)
        for m in msgs:
            server.send_message(m)
            sent += 1
            if limit > 0 and sent % limit == 0:
                elapsed = time.time() - window_start
                sleep_for = max(0, 60 - elapsed)
                if sleep_for > 0:
                    time.sleep(sleep_for)
                window_start = time.time()

                

# -------------------- CSV log --------------------
def write_csv(rows: List[Dict], path: str):
    if not rows:
        return
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        w.writeheader()
        w.writerows(rows)

# -------------------- Main --------------------
def main():
    rows = fetch_rows()
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_csv = str(config.output_dir(JOB) / f"credit_mail_candidates_{stamp}.csv")
    write_csv(rows, out_csv)   # always logs every candidate, even in test mode

    if not rows:
        print(f"[{config.mode(JOB)}] No customers to email.")
        return

    msgs = []
    for r in rows:
        to_addr = (r.get("customer_email") or "").lower()   # the real customer
        cc_list = _as_list([(r.get("sales_person_email") or "").lower(), *FIXED_CC])
        if TEST_MODE:
            # Redirect: nothing reaches the customer or sales person.
            msgs.append(build_message(", ".join(TEST_TO), r,
                                      f"[TEST] {SUBJECT} (intended: {to_addr})", cc=None))
        else:
            msgs.append(build_message(to_addr, r, SUBJECT, cc=cc_list))

    if TEST_MODE and len(msgs) > TEST_MAX:
        print(f"[test] {len(rows)} candidates; sending only the first {TEST_MAX} (CREDIT_TEST_MAX).")
        msgs = msgs[:TEST_MAX]

    send_messages(msgs)
    dest = f"{', '.join(TEST_TO)} (test redirect)" if TEST_MODE else "customers"
    print(f"[{config.mode(JOB)}] Sent {len(msgs)} email(s) to {dest}. CSV: {out_csv}")

if __name__ == "__main__":
    main()
