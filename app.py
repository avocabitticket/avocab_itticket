from flask import Flask, request, render_template, redirect, url_for
import openpyxl
from datetime import datetime
import os
import smtplib
import requests
from email.message import EmailMessage

# ===============================
# FLASK APP
# ===============================
app = Flask(__name__)

# ===============================
# FILE CONFIG
# ===============================
EXCEL_FILE = "IT_Tickets.xlsx"
SHEET_NAME = "Tickets"

# ===============================
# EMAIL CONFIGURATION
# ===============================
SMTP_SERVER = "smtp.gmail.com"
SMTP_PORT = 587
EMAIL_SENDER = "cb.chandreshbarot@gmail.com"
EMAIL_PASSWORD = "qcqpdjjvvxblzvwl"  # Use ENV in production

IT_TEAM_EMAILS = ["chandresh.barot@avocab.com"]

# ===============================
# WHATSAPP CONFIGURATION
# ===============================
WHATSAPP_TOKEN = "YOUR_META_TOKEN"
PHONE_ID = "YOUR_PHONE_NUMBER_ID"
IT_ADMIN_MOBILE = "9687667083"

# ===============================
# INITIALIZE EXCEL FILE
# ===============================
def init_excel():
    if not os.path.exists(EXCEL_FILE):
        wb = openpyxl.Workbook()
        sheet = wb.active
        sheet.title = SHEET_NAME
        sheet.append([
            "TicketID", "CreatedAt", "Employee", "Department", "Issue",
            "Priority", "Description", "Status", "UpdatedAt", "Log", "AdminRemarks"
        ])
        wb.save(EXCEL_FILE)

init_excel()

# ===============================
# HELPER: NEXT TICKET ID
# ===============================
def get_next_ticket_id(sheet):
    if sheet.max_row < 2:
        return "TCK-0001"
    last_ticket = sheet.cell(row=sheet.max_row, column=1).value
    number = int(last_ticket.split("-")[1]) + 1
    return f"TCK-{number:04d}"

# ===============================
# SEND EMAIL
# ===============================
def send_ticket_email(ticket_id, employee, department, issue, priority, description):
    msg = EmailMessage()
    msg["Subject"] = f"New IT Ticket Created | {ticket_id}"
    msg["From"] = EMAIL_SENDER
    msg["To"] = ", ".join(IT_TEAM_EMAILS)

    msg.set_content(f"""
New IT Support Ticket Created

Ticket ID   : {ticket_id}
Employee    : {employee}
Department  : {department}
Issue Type  : {issue}
Priority    : {priority}

Description:
{description}

Dashboard:
http://localhost:5000/tickets
""")

    with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
        server.starttls()
        server.login(EMAIL_SENDER, EMAIL_PASSWORD)
        server.send_message(msg)

# ===============================
# SEND WHATSAPP MESSAGE
# ===============================
def send_whatsapp(message, mobile):
    url = f"https://graph.facebook.com/v18.0/{PHONE_ID}/messages"
    headers = {
        "Authorization": f"Bearer {WHATSAPP_TOKEN}",
        "Content-Type": "application/json"
    }
    payload = {
        "messaging_product": "whatsapp",
        "to": mobile,
        "type": "text",
        "text": {"body": message}
    }
    requests.post(url, headers=headers, json=payload)

# ===============================
# HOME PAGE
# ===============================
@app.route("/")
def home():
    return render_template("index.html")

# ===============================
# CREATE TICKET
# ===============================
@app.route("/submit", methods=["POST"])
def submit_ticket():
    data = request.form
    wb = openpyxl.load_workbook(EXCEL_FILE)
    sheet = wb[SHEET_NAME]

    ticket_id = get_next_ticket_id(sheet)
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    employee = data.get("name", "").upper().strip()
    description = data.get("description", "").title().strip()

    sheet.append([
        ticket_id, now, employee,
        data.get("department"),
        data.get("issue"),
        data.get("priority"),
        description,
        "Open",
        now,
        f"{now} - Ticket Created",
        ""
    ])
    wb.save(EXCEL_FILE)

    # EMAIL
    try:
        send_ticket_email(
            ticket_id, employee,
            data.get("department"),
            data.get("issue"),
            data.get("priority"),
            description
        )
    except Exception as e:
        print("Email failed:", e)

    # WHATSAPP
    try:
        whatsapp_msg = f"""
🟢 New IT Ticket Created

Ticket ID: {ticket_id}
Employee: {employee}
Priority: {data.get("priority")}

Action:
http://localhost:5000/tickets
"""
        send_whatsapp(whatsapp_msg, IT_ADMIN_MOBILE)
    except Exception as e:
        print("WhatsApp failed:", e)

    return redirect(url_for("home"))

# ===============================
# VIEW TICKETS
# ===============================
@app.route("/tickets")
def view_tickets():
    wb = openpyxl.load_workbook(EXCEL_FILE)
    sheet = wb[SHEET_NAME]
    tickets = []

    for row in sheet.iter_rows(min_row=2, values_only=True):
        if row[7] != "Closed":
            tickets.append({
                "ticket_id": row[0],
                "employee": row[2],
                "department": row[3],
                "issue": row[4],
                "priority": row[5],
                "description": row[6],
                "status": row[7]
            })

    return render_template("tickets.html", tickets=tickets)

# ===============================
# UPDATE STATUS + REMARKS
# ===============================
@app.route("/update_status", methods=["POST"])
def update_status():
    ticket_id = request.form.get("ticket_id")
    new_status = request.form.get("status")
    remarks = request.form.get("remarks", "")[:1000]
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    wb = openpyxl.load_workbook(EXCEL_FILE)
    sheet = wb[SHEET_NAME]

    for r in range(2, sheet.max_row + 1):
        if sheet.cell(r, 1).value == ticket_id:
            sheet.cell(r, 8).value = new_status
            sheet.cell(r, 9).value = now
            log = sheet.cell(r, 10).value or ""
            log += f"\n{now} - {new_status}"
            sheet.cell(r, 10).value = log
            if new_status == "Closed":
                sheet.cell(r, 11).value = remarks
            break

    wb.save(EXCEL_FILE)
    return redirect(url_for("view_tickets"))

# ===============================
# START SERVER
# ===============================
if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5000, debug=True)
