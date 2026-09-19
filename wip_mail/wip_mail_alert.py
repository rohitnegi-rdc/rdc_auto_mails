import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import config  # shared settings (.env at repo root)

import pandas as pd
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from datetime import datetime, timedelta
import os

# -----------------------------
# YESTERDAY DATE
# -----------------------------
yesterday = datetime.now() - timedelta(days=1)
# from_date = datetime.now() - timedelta(days=7)
p_from_date = yesterday.strftime('%d-%b-%Y') + " 00:00:00"
p_to_date   = yesterday.strftime('%d-%b-%Y') + " 23:59:59"

# -----------------------------
# ORACLE CONNECTION
# -----------------------------
conn = config.oracle_connect()

# -----------------------------
# QUERY
# -----------------------------
query = """
SELECT
    wmti.created_by_name,
    wmti.creation_date,
    process_status_meaning,
    ood.organization_name,
    wip_entity_name job_id,
    msib.segment1 item_code
FROM
    apps.wip_move_txn_interface_v wmti,
    apps.org_organization_definitions ood,
    apps.mtl_system_items_b msib
WHERE
    wmti.organization_id = msib.organization_id
    AND wmti.primary_item_id = msib.inventory_item_id
    AND wmti.organization_id = ood.organization_id
    AND wmti.creation_date BETWEEN 
        TO_DATE(:p_from_date,'DD-MON-YYYY HH24:MI:SS')
        AND 
        TO_DATE(:p_to_date,'DD-MON-YYYY HH24:MI:SS')
"""

df = pd.read_sql(query, conn, params={
    "p_from_date": p_from_date,
    "p_to_date": p_to_date
})

conn.close()

# -----------------------------
# SEND MAIL ONLY IF DATA EXISTS
# -----------------------------
if not df.empty:

    file_name = str(config.output_dir("wip") / f"WIP_Move_Interface_{yesterday.strftime('%d-%b-%Y')}.xlsx")
    df.to_excel(file_name, index=False)

    msg = MIMEMultipart()
    to, cc = config.recipients("wip")
    msg['From'] = config.SMTP_FROM
    msg['To'] = ", ".join(to)
    if cc:
        msg['Cc'] = ", ".join(cc)
    msg['Subject'] = f"{config.subject_prefix('wip')}WIP Move Transaction Report - {yesterday.strftime('%d-%b-%Y')}"

    # Convert dataframe to HTML
    html_table = df.to_html(index=False)

    body = f"""
    <html>
    <body>
    <p>WIP Move Transactions for {yesterday.strftime('%d-%b-%Y')}</p>
    {html_table}
    <br>
    <p>Attached Excel for reference.</p>
    </body>
    </html>
    """

    msg.attach(MIMEText(body, 'html'))

    # Attachment
    with open(file_name, "rb") as attachment:
        part = MIMEBase("application", "octet-stream")
        part.set_payload(attachment.read())

    encoders.encode_base64(part)
    part.add_header(
        "Content-Disposition",
        f"attachment; filename={os.path.basename(file_name)}",
    )

    msg.attach(part)

    # Send Mail
    with config.smtp_server() as server:
        server.sendmail(msg['From'], to + cc, msg.as_string())

    print(f"Mail Sent Successfully [{config.mode('wip')}] -> {', '.join(to + cc)}")

    os.remove(file_name)

else:
    print("No Data Found - Mail Not Sent")