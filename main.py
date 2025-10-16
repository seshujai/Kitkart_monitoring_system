from collections import defaultdict
import webbrowser
from flask import Flask, render_template, redirect, request, flash, jsonify,send_file,url_for
import json
from pathlib import Path
import io
from random import randint
import plotly.express as px
from openpyxl.utils.datetime import from_excel
import serial
import openpyxl
import os
import socket
import threading
import time
from datetime import datetime, timedelta,date
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
import pandas as pd
import traceback
import logging
from logging.handlers import RotatingFileHandler
from flask import send_from_directory
import schedule
from zone_calculations import zone_calculator 


def setup_logger(log_filename='app.log'):
    """Sets up logging to a file with rotation."""
    # Create a logs folder if it doesn't exist
    if not os.path.exists('logs'):
        os.makedirs('logs')

    log_path = os.path.join('logs', log_filename)

    # Configure rotating log file (1MB max, keep 3 backups)
    handler = RotatingFileHandler(log_path, maxBytes=1_000_000, backupCount=3)
    formatter = logging.Formatter(
        '[%(asctime)s] %(levelname)s in %(module)s: %(message)s'
    )
    handler.setFormatter(formatter)

    # Set up the root logger
    logger = logging.getLogger()
    logger.setLevel(logging.INFO)
    logger.addHandler(handler)

    # Optional: Log that logging has started
    logger.info("Logging initialized.")

BACKUP_FOLDER = "backup"
BACKUP_FILE = os.path.join(BACKUP_FOLDER, "backup.xlsx")



app = Flask(__name__)
app.secret_key = "your_secret_key"

EXCEL_FILE = "rfid_log.xlsx"

df_uid = pd.read_excel('UID NUMBER.xlsx')
UID_TROLLEY_MAPPING = dict(zip(df_uid['UID'].astype(str), df_uid['Trolley ID']))



EMAIL_ADDRESS ="trimchasistrolleytpmalert@gmail.com"
EMAIL_PASSWORD = "cyqd dpvx jmjl xtbb"  
RECIPIENT_EMAILS = ['seshanjai@gmail.com']#'saravanan.rajagopal@rnaipl.com',

HOST = "0.0.0.0"
PORT = 9000
clients = {'sockets': [], 'lock': threading.Lock()}

@app.route('/favicon.ico')
def favicon():
    return send_from_directory('static', 'favicon.ico', mimetype='image/vnd.microsoft.icon')

@app.route('/download_excel')
def download_excel():
    trolley_prefix = request.args.get('trolley_prefix')
    print(f"Filter: {trolley_prefix}")

    # Load the data
    df = pd.read_excel(EXCEL_FILE)

    # Apply filter
    if trolley_prefix:
        df = df[df['Trolley Name'].str.startswith(trolley_prefix)]

    # Save filtered data to an in-memory Excel file
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name='filtered_data.xlsx',
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


#setup_logger()

EXCEL_FILE = "rfid_log.xlsx"
def create_excel_file():
    if not os.path.exists(EXCEL_FILE):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "RFID Log"
        ws.append([
            "Auto-ID", "UID", "Entry Date", "Trolley Name", "Entry Time", "Exit Date", "Exit Time",
            "TPM Category", "Due Date", "User Name",
            "Previous Completed Date", "Trolley Category", "Action Taken", "Check Point","Concern"
        ])
        wb.save(EXCEL_FILE)
        print("Created new Excel file with 13 columns.")

BACKUP_FILE = "rfid_log_backup.xlsx"
#setup_logger()
def create_backup_excel_file():
    """Create backup log file if not exists"""
    if not os.path.exists(BACKUP_FILE):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Backup Log"
        ws.append([
            "Auto-ID", "UID", "Entry Date", "Trolley Name", "Entry Time", "Exit Date", "Exit Time",
            "TPM Category", "Due Date", "User Name",
            "Previous Completed Date", "Trolley Category", "Action Taken", "Check Point","Concern"
        ])
        wb.save(BACKUP_FILE)
        print("Created new Backup Excel file.")


def backup_all():
    if not os.path.exists(EXCEL_FILE):
        print("Main file does not exist yet.")
        return

    # Create backup folder if not exists
    os.makedirs(BACKUP_FOLDER, exist_ok=True)

    # Read full main sheet
    df_main = pd.read_excel(EXCEL_FILE)

    # Save full copy into backup.xlsx (always overwritten)
    df_main.to_excel(BACKUP_FILE, index=False)

    # Save full copy into daily backup with timestamp
    today_file = os.path.join(BACKUP_FOLDER, f"backup_{datetime.now().strftime('%Y%m%d')}.xlsx")
    df_main.to_excel(today_file, index=False)

    print(f"Full sheet copied to {BACKUP_FILE} and {today_file}")


def log_rfid_entry(uid, user_name=None):
    uid = str(uid)
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb.active
    now = datetime.now()

    # Check 24-hour rule
    latest_entry_datetime = None
    for row in reversed(list(ws.iter_rows(min_row=2, values_only=False))):
        if row[1].value == uid:
            entry_date = row[2].value  # Column 3: Entry date
            entry_time = row[4].value  # Column 5: Entry time

            if entry_date and entry_time:
                try:
                    if isinstance(entry_date, str):
                        entry_date = datetime.strptime(entry_date, "%Y-%m-%d").date()
                    if isinstance(entry_time, str):
                        entry_time = datetime.strptime(entry_time, "%H:%M:%S").time()
                    combined = datetime.combine(entry_date, entry_time)
                    latest_entry_datetime = combined
                    break
                except Exception as e:
                    print(f"Date/time parse error: {e}")

    if latest_entry_datetime and now - latest_entry_datetime < timedelta(hours=24):
        remaining = timedelta(hours=24) - (now - latest_entry_datetime)
        print(f"UID {uid} scanned within 24 hours. Entry denied. Try again after: {remaining}.")
        return

    # Get next Auto-ID
    max_id = 0
    for row in ws.iter_rows(min_row=2, max_col=1, values_only=True):
        try:
            if row[0]:
                max_id = max(max_id, int(row[0]))
        except:
            pass
    next_id = max_id + 1

    trolley_number = UID_TROLLEY_MAPPING.get(uid, "Unknown Trolley")

    ws.append([
        next_id,
        uid,
        now.strftime("%Y-%m-%d"),
        trolley_number,
        now.strftime("%H:%M:%S"),
        None, None, None, None,
        user_name,
        None, None, None, None
    ])
    wb.save(EXCEL_FILE)
    print(f"Logged Auto-ID {next_id}, UID {uid} with Trolley {trolley_number} and User Name {user_name}.")

@app.route('/test-error')
def test_error():
    try:
        1 / 0  # Force an error
    except Exception as e:
        app.logger.error("Test error occurred: %s", traceback.format_exc())
        return "An error occurred. Check log."

@app.errorhandler(Exception)
def handle_all_exceptions(e):
    app.logger.error("Unhandled Exception: %s", traceback.format_exc())
    return "An internal error occurred. Please check logs.", 500

import re  # Add this at the top

@app.route('/records', methods=['GET', 'POST'])
def edit_record():
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb.active

    records = []
    today = datetime.now().date()
    trolley_prefixes = set()
    trolley_prefix = request.args.get('trolley_prefix', '')

    for row in ws.iter_rows(min_row=2, values_only=False):
        row = list(row) + [None] * (13 - len(row))
        record_id = row[0].value
        uid = row[1].value
        entry_date = row[2].value

        due_date_cell = row[8].value
        if isinstance(due_date_cell, str):
            try:
                due_date_obj = datetime.strptime(due_date_cell, '%Y-%m-%d').date()
            except ValueError:
                due_date_obj = None
        elif isinstance(due_date_cell, datetime):
            due_date_obj = due_date_cell.date()
        else:
            due_date_obj = due_date_cell

        if due_date_obj and due_date_obj >= today:
            days_left = (due_date_obj - today).days
        else:
            days_left = None

        trolley_name = row[3].value
        if trolley_prefix:
            match = re.match(r'^([a-zA-Z]+)', trolley_name or '')
            if not match or match.group(1).lower() != trolley_prefix.lower():
                continue

        if trolley_name:
            match = re.match(r'^([a-zA-Z]+)', trolley_name)
            if match:
                trolley_prefixes.add(match.group(1))

        records.append({
            'record_id': record_id,
            'uid': uid,
            'entry_date': entry_date.strftime('%Y-%m-%d') if isinstance(entry_date, (datetime, date)) else entry_date,
            'trolley_name': trolley_name,
            'entry_time': row[4].value,
            'exit_date': row[5].value.strftime('%Y-%m-%d') if isinstance(row[5].value, (datetime, date)) else row[5].value,
            'exit_time': row[6].value,
            'remark': row[7].value,
            'due_date': due_date_obj.strftime('%Y-%m-%d') if due_date_obj else '',
            'user_name': row[9].value,
            'previous_completed_date': row[10].value,
            'trolley_category': row[11].value,
            'action_taken': row[12].value,
            'check_point': row[13].value,
            'concern': row[14].value,
            'days_left': days_left,
        })

    if request.method == 'POST':
        uid = request.form['uid']
        remarks = request.form['TPM Category']
        for row in ws.iter_rows(min_row=2, values_only=False):
            if row[1].value == uid:
                row[6].value = remarks
                flash(f"Updated record for UID {uid}.")
                wb.save(EXCEL_FILE)
                break
        return redirect(f'/records?trolley_prefix={trolley_prefix}')

    # --- Calculate IN and OUT counts ---
    in_count = sum(1 for r in records if r['entry_time'])
    out_count = sum(1 for r in records if r['exit_time'])

    # Sort and prepare
    records.sort(key=lambda x: int(x['record_id']) if x['record_id'] is not None else 0, reverse=True)
    trolley_names = sorted(trolley_prefixes)

    df = pd.read_excel("C:/Users/TANSAM-2/Downloads/kitkart/kitkart/REPAIR_LOG_LOCAL.xlsx")
    pending_count = df["action status"].isna().sum()

    return render_template(
        "records.html",
        records=records,
        trolley_names=trolley_names,
        trolley_prefix=trolley_prefix,
        pending_count=pending_count,
        in_count=in_count,
        out_count=out_count
    )




def find_record_by_auto_id(ws, auto_id):
    for row in ws.iter_rows(min_row=2):
        if row[0].value == auto_id:
            return row
    return None


def get_latest_check_record(ws, uid, exclude_auto_id=None):
    latest_record = None
    latest_date = date.min
    latest_remark = None
    print(uid)
    for row in ws.iter_rows(min_row=2):
        if row[1].value == uid and (exclude_auto_id is None or row[0].value != exclude_auto_id):
            remark = str(row[7].value) if row[7].value else ""

            if remark in ['Primary Check', 'Complete Check','Complete Check For Synchro']:
                completed_date = row[10].value

                # Convert to date object if needed
                if isinstance(completed_date, str):
                    try:
                        completed_date = datetime.strptime(completed_date, '%Y-%m-%d').date()
                    except ValueError:
                        continue
                elif isinstance(completed_date, datetime):
                    completed_date = completed_date.date()
                elif not isinstance(completed_date, date):
                    continue

                if completed_date and completed_date > latest_date:
                    latest_date = completed_date
                    latest_record = row
                    latest_remark = remark
                    

    return latest_record, latest_remark


@app.route('/update_record/<int:record_id>', methods=['GET', 'POST'])
def update_record(record_id):
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb.active

    record_row = find_record_by_auto_id(ws, record_id)
    if not record_row:
        flash(f"Auto-ID {record_id} not found.")
        return redirect('/records')

    uid = record_row[1].value
    latest_check_record, latest_remark = get_latest_check_record(ws, uid, exclude_auto_id=record_id)

    next_check_type = None
    if latest_remark == 'Primary Check':
        next_check_type = 'Complete Check'
    elif latest_remark == 'Complete Check':
        next_check_type = 'Primary Check'

    # Prepare record data for template
    record_data = {
        'auto_id': record_id,
        'uid': uid,
        'trolley_name': record_row[3].value,
        'previous_completed_date': record_row[10].value,
        'due_date': None,
        'current_remark': (record_row[7].value or '').lower(),
        'days_left': None,
        'next_check_type': next_check_type
    }

    # Calculate days left if there's a due date
    if latest_check_record and latest_check_record[8].value:
        due_date = latest_check_record[8].value
        if isinstance(due_date, str):
            try:
                due_date = datetime.strptime(due_date, '%Y-%m-%d').date()
            except ValueError:
                due_date = None
        elif isinstance(due_date, datetime):
            due_date = due_date.date()

        if due_date and isinstance(due_date, date):
            try:
                days_left = (due_date - date.today()).days
                record_data['due_date'] = due_date
                record_data['days_left'] = days_left
            except TypeError:
                record_data['days_left'] = None

    # Determine whether to allow remarks options
    allow_all_remarks = False  # Default is not showing all options
    if record_data['days_left'] is None or record_data['days_left'] <= 7:
        allow_all_remarks = True  # Show all remarks options if more than 30 days left

    if request.method == 'POST':
        if latest_check_record and latest_check_record[11].value:
            trolley_category = latest_check_record[11].value
        else:
            trolley_category = request.form.get('trolley_category') or ''

        remarks_input = request.form['TPM Category']

        # NEW: Handle the associative array format
        form_data = request.form.to_dict(flat=False)

        # Get all checkbox groups that were checked
        checked_ids = []
        check_points = []
        concerns = []
        actions_taken = []

        # Process each checkbox group
        for key in form_data:
            if key.startswith('check_points['):
                # Extract the unique ID
                uid = key.split('[')[1].rstrip(']')
                checked_ids.append(uid)

                # Get the corresponding values
                check_points.append(form_data[f'check_points[{uid}]'][0])
                concerns.append(form_data.get(f'concerns[{uid}]', [''])[0])
                actions_taken.append(form_data.get(f'actions_taken[{uid}]', [''])[0])

        print("Processed data:")
        print("Check Points:", check_points)
        print("Concerns:", concerns)
        print("Actions Taken:", actions_taken)

        user_name = request.form['user_name']

        exit_datetime = datetime.now()
        exit_date = exit_datetime.date().strftime('%Y-%m-%d')
        exit_time = exit_datetime.time().strftime('%H:%M:%S')

        # Convert lists to formatted strings for Excel
        concern_data = ', '.join([c.strip() for c in concerns if c.strip()])
        action_data = ', '.join([at.strip() for at in actions_taken if at.strip()])
        checkpoint_data = ', '.join([cp.strip() for cp in check_points if cp.strip()])

        # Save to Excel
        record_row[12].value = action_data  # Action Taken column
        record_row[13].value = checkpoint_data  # Check Point column
        record_row[14].value = concern_data # Check Point column

        # Update static fields
        record_row[11].value = trolley_category  # Column D: Trolley (can be updated)
        record_row[13].value = ', '.join([cp.strip() for cp in check_points])  # Check Point column
        if len(record_row) > 14:
            record_row[14].value = concern_data

        record_row[9].value = user_name
        record_row[6].value = exit_time
        record_row[5].value = exit_date

        # Handle trolley category (column K) - Preserve original for repairs
        if remarks_input == 'Repair' and latest_check_record:
            # For repairs, keep the original trolley category from the check record
            record_row[11].value = latest_check_record[11].value  # Original trolley category
        else:
            # For checks, update trolley category with user input
            record_row[11].value = trolley_category

        # Handle remarks and due dates
        record_row[7].value = remarks_input
        print(remarks_input)

        if remarks_input in ['Primary Check', 'Complete Check','Complete Check For Synchro']:
            previous_completed_date_input = request.form.get('previous_completed_date')
            try:
                completed_date = datetime.strptime(previous_completed_date_input, '%Y-%m-%d').date()
            except ValueError:
                flash("Invalid date format for Previous Completed Date.")
                return redirect(request.url)

            if remarks_input == 'Primary Check':
                due_date = completed_date + timedelta(days=90)
            elif remarks_input == 'Complete Check':
                due_date = completed_date + timedelta(days=90)
            elif remarks_input == 'Complete Check For Synchro':
                due_date = completed_date + timedelta(days=180)

            record_row[8].value = due_date.strftime('%Y-%m-%d')
            record_row[10].value = completed_date.strftime('%Y-%m-%d')

        elif remarks_input == 'Repair':
            if latest_check_record:
                record_row[8].value = latest_check_record[8].value  # Due date
                record_row[10].value = latest_check_record[10].value  # Completed date
            else:
                record_row[8].value = (date.today() + timedelta(days=7)).strftime('%Y-%m-%d')
                record_row[10].value = date.today().strftime('%Y-%m-%d')

        wb.save(EXCEL_FILE)
        flash("Record updated successfully!")
        return redirect('/records')

    # After record_data is created, add:
    allow_edit_trolley = not (latest_check_record and latest_check_record[11].value)
    edit_previous_completed = (
            record_data['days_left'] is None or record_data['days_left'] <= 7
    )

    # fallback if parsing fails

    # Determine available options for GET request
    has_check_record = latest_check_record is not None
    current_remark = (record_row[7].value or '').lower()
    is_near_expiry = record_data['days_left'] is not None and record_data['days_left'] <= 7

    return render_template(
        'update_form.html',
        record=record_data,
        has_check_record=has_check_record,
        is_near_expiry=is_near_expiry,
        current_remark=current_remark,
        allow_edit_trolley=allow_edit_trolley,
        edit_previous_completed=edit_previous_completed,
        allow_all_remarks=allow_all_remarks,
        next_check_type=next_check_type
    )

last_scan_time = {}

def handle_client(client_socket, client_address):
    global last_scan_time
    TAG_LENGTH = 38  # Length of a single UID in characters

    try:
        while True:
            data = client_socket.recv(4096)

            if not data:
                break

            uid_data = data.hex().upper().strip()
            print(f"Raw UID data received from {client_address}: {uid_data}")

            # Process each UID chunk
            for i in range(0, len(uid_data), TAG_LENGTH):
                uid = uid_data[i:i + TAG_LENGTH]

                # Ignore if it's not a complete UID
                if len(uid) != TAG_LENGTH:
                    print(f"Incomplete or corrupted UID received: {uid}")
                    continue

                # Check UID prefix rule
                if not uid.startswith("BB"):
                    print(f"Ignored UID (does not start with 'BB'): {uid}")
                    continue

                current_time = time.time()
                if uid in last_scan_time and (current_time - last_scan_time[uid]) < 5:
                    print(f"Ignored duplicate scan for UID {uid}")
                    continue

                last_scan_time[uid] = current_time
                print(f"Received RFID from {client_address}: {uid}")
                log_rfid_entry(uid)

    except Exception as e:
        print(f"Error handling client {client_address}: {e}")
    finally:
        print(f"Client {client_address} disconnected.")
        with clients['lock']:
            if client_socket in clients['sockets']:
                clients['sockets'].remove(client_socket)
        client_socket.close()

        
def start_socket_server():
    server_socket = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    server_socket.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
    server_socket.bind((HOST, PORT))
    server_socket.listen(5)

    print(f"RFID Server listening on {HOST}:{PORT}")

    while True:
        client_socket, client_address = server_socket.accept()
        print(f"Accepted connection from {client_address}")
        with clients['lock']:
            clients['sockets'].append(client_socket)

        client_thread = threading.Thread(target=handle_client, args=(client_socket, client_address))
        client_thread.daemon = True
        client_thread.start()

@app.route('/')
def index():
    return redirect('/records')


# File to store sent notifications
NOTIFICATION_TRACKER_FILE = Path("sent_notifications.json")


def load_sent_notifications():
    if NOTIFICATION_TRACKER_FILE.exists():
        with open(NOTIFICATION_TRACKER_FILE, "r") as f:
            return set(json.load(f))
    return set()


def save_sent_notifications(notifications):
    with open(NOTIFICATION_TRACKER_FILE, "w") as f:
        json.dump(list(notifications), f)


def send_email(trolleys_due):
    """Send a single email with all expiring trolleys"""
    subject = "Due Date Notification for Trolleys"
    
    # Group trolleys by days left for better organization
    urgent_trolleys = [t for t in trolleys_due if t[3] == 3]  # 3 days left
    warning_trolleys = [t for t in trolleys_due if t[3] == 7]  # 7 days left
    
    # Create HTML email with styling
    body = """
    <html>
    <head>
        <style>
            body {
                font-family: Arial, sans-serif;
                line-height: 1.6;
                color: #333;
            }
            .header {
                background-color: #f8f9fa;
                padding: 15px;
                border-left: 4px solid #007bff;
                margin-bottom: 20px;
            }
            .urgent-section {
                background-color: #fff3cd;
                border: 1px solid #ffeaa7;
                border-radius: 5px;
                padding: 15px;
                margin: 15px 0;
            }
            .warning-section {
                background-color: #d1ecf1;
                border: 1px solid #bee5eb;
                border-radius: 5px;
                padding: 15px;
                margin: 15px 0;
            }
            .urgent-title {
                color: #856404;
                font-weight: bold;
                font-size: 16px;
                margin-bottom: 10px;
            }
            .warning-title {
                color: #0c5460;
                font-weight: bold;
                font-size: 16px;
                margin-bottom: 10px;
            }
            .trolley-item {
                padding: 8px 5px;
                border-bottom: 1px solid #eee;
            }
            .trolley-item:last-child {
                border-bottom: none;
            }
            .footer {
                margin-top: 20px;
                padding-top: 15px;
                border-top: 1px solid #eee;
                color: #666;
            }
            .highlight {
                background-color: #fff3cd;
                padding: 2px 5px;
                border-radius: 3px;
                font-weight: bold;
            }
        </style>
    </head>
    <body>
        <div class="header">
            <h2>Due Date Notification for Trolleys</h2>
        </div>
        
        <p>Dear User,</p>
        
        <p>The following trolleys are due soon:</p>
    """
    
    # Add urgent trolleys (3 days left)
    if urgent_trolleys:
        body += """
        <div class="urgent-section">
            <div class="urgent-title">🚨 URGENT - Due in 3 days</div>
        """
        for uid, trolley_id, trolley_name, days_left, due_date in urgent_trolleys:
            body += f"""
            <div class="trolley-item">
                • <strong>Trolley Name:</strong> {trolley_name.title()} | <strong>Due Date:</strong> <span class="highlight">{due_date}</span>
            </div>
            """
        body += "</div>"
    
    # Add warning trolleys (7 days left)
    if warning_trolleys:
        body += """
        <div class="warning-section">
            <div class="warning-title">⚠️ Warning - Due in 7 days</div>
        """
        for uid, trolley_id, trolley_name, days_left, due_date in warning_trolleys:
            body += f"""
            <div class="trolley-item">
                • <strong>Trolley Name:</strong> {trolley_name.title()} | <strong>Due Date:</strong> {due_date}
            </div>
            """
        body += "</div>"
    
    body += """
        <div class="footer">
            <p>Please take necessary actions to avoid any inconvenience.</p>
            <p><strong>Best regards,</strong><br>Your KITKART TEAM</p>
        </div>
    </body>
    </html>
    """

    msg = MIMEMultipart()
    msg['From'] = EMAIL_ADDRESS
    msg['To'] = ', '.join(RECIPIENT_EMAILS)
    msg['Subject'] = subject
    
    # Attach HTML content
    msg.attach(MIMEText(body, 'html'))

    try:
        with smtplib.SMTP('smtp.gmail.com', 587) as server:
            server.starttls()
            server.login(EMAIL_ADDRESS, EMAIL_PASSWORD)
            server.send_message(msg)
            print(f"✅ Email sent successfully with {len(trolleys_due)} trolleys.")
        return True
    except Exception as e:
        print(f"❌ Failed to send email: {e}")
        return False


def check_due_dates():
    sent_notifications = load_sent_notifications()
    new_notifications = set()

    try:
        wb = openpyxl.load_workbook(EXCEL_FILE)
        ws = wb.active
        today = datetime.now().date()
        
        # Collect all trolleys that are due
        all_due_trolleys = []
        
        for row in ws.iter_rows(min_row=2, values_only=False):
            uid = str(row[1].value).strip() if row[1].value else ""
            trolley_id = str(row[2].value).strip() if row[2].value else ""
            trolley_name = str(row[3].value).strip().lower() if row[3].value else ""
            due_date_cell = row[8].value

            if uid and trolley_name and due_date_cell:
                try:
                    # Normalize due_date
                    if isinstance(due_date_cell, str):
                        due_date = datetime.strptime(due_date_cell, '%Y-%m-%d').date()
                    else:
                        due_date = due_date_cell.date()

                    days_left = (due_date - today).days
                    
                    # Create unique identifier for this trolley notification
                    notification_key = f"{uid}_{trolley_id}_{trolley_name}_{due_date.strftime('%Y-%m-%d')}"
                    
                    if days_left in (3, 7) and notification_key not in sent_notifications:
                        # Add trolley to the list with all relevant information including due_date
                        all_due_trolleys.append((uid, trolley_id, trolley_name, days_left, due_date.strftime('%Y-%m-%d')))
                        new_notifications.add(notification_key)
                        print(f"📋 Added to queue: {trolley_name} - {days_left} days left")

                except Exception as e:
                    print(f"❌ Error processing row for UID {uid}, Trolley {trolley_name}: {e}")

        # Send single email with all due trolleys if any are found
        if all_due_trolleys:
            print(f"📧 Preparing to send email with {len(all_due_trolleys)} trolleys...")
            if send_email(all_due_trolleys):
                print(f"✅ Email sent successfully with {len(all_due_trolleys)} trolleys")
                # Mark all notifications as successfully sent
                sent_notifications.update(new_notifications)
                save_sent_notifications(sent_notifications)
                print(f"💾 Saved {len(new_notifications)} notifications to prevent duplicates")
            else:
                print("❌ Failed to send email - notifications will not be marked as sent")
        else:
            print("ℹ️ No due trolleys found for notification")

    except Exception as e:
        print(f"❌ Error in check_due_dates: {e}")

#check_due_dates()



@app.route('/get_tpm_counts', methods=['POST'])
def get_tpm_counts():
    from datetime import datetime
    from flask import request, jsonify
    import pandas as pd

    trolley_type = request.json.get('trolleyType')
    print("Requested trolley type:", trolley_type)

    if not trolley_type:
        return jsonify({'error': 'Missing trolleyType'}), 400

    try:
        # Load main data
        df = pd.read_excel('rfid_log.xlsx')

        # Load repair data
        df_repair = pd.read_excel('C:/Users/TANSAM-2/Downloads/kitkart/kitkart/REPAIR_LOG_LOCAL.xlsx')
        df_repair.columns = [col.strip() for col in df_repair.columns]

        # Map zone names
        zone_mapping = {
            'DOOR SUB': 'DS', 'TRIM B LH': 'TBLH', 'TRIM B RH': 'TBRH',
            'TRIM A LH': 'TALH', 'TRIM A RH': 'TARH', 'CHASSIS TRIM': 'CT'
        }
        df_repair['zone'] = df_repair['zone'].str.strip().map(zone_mapping)
        df_repair = df_repair.dropna(subset=['zone'])
        df_repair['trolley number'] = df_repair['trolley number'].astype(str).str.zfill(2)
        df_repair['Trolley Name'] = df_repair['zone'] + df_repair['trolley number']
        df_repair['TPM Category'] = 'repair'
        df_repair['Exit Date'] = pd.to_datetime(df_repair['completion time'], errors='coerce')

        # Merge main and repair data
        df = pd.concat([df, df_repair], ignore_index=True)

        # Normalize and clean data
        df['Exit Date'] = pd.to_datetime(df['Exit Date'], errors='coerce')
        df['TPM Category'] = df['TPM Category'].astype(str).str.strip().str.lower()
        df['Trolley Type'] = df['Trolley Name'].str.replace(r'\d+', '', regex=True).str.strip()


        # Debug print
        

        now = datetime.now()
        current_month = now.month
        current_year = now.year

        # Filter by current month and trolley type
        df_filtered = df[
            (df['Exit Date'].dt.month == current_month) &
            (df['Exit Date'].dt.year == current_year) &
            (df['Trolley Type'].str.upper() == trolley_type.upper())
        ]

        # More debug info


        # Count each TPM Category
        repair_count = df_filtered[df_filtered['TPM Category'] == 'repair'].shape[0]
        primary_check_count = df_filtered[df_filtered['TPM Category'] == 'primary check'].shape[0]
        complete_check_count = df_filtered[df_filtered['TPM Category'] == 'complete check'].shape[0]

        return jsonify({
            'repair': repair_count,
            'primary_check': primary_check_count,
            'complete_check': complete_check_count,
            'debug': {
                'total_records': len(df_filtered),
                'trolley_types_found': df_filtered['Trolley Type'].unique().tolist()
            }
        })

    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': str(e)}), 500

@app.route('/get_priority_zones_data')
def get_priority_zones_data():
    try:
        # Debug: Print that we're starting
        print("Starting priority zones data processing...")
        
        # 1. Load the data
        df = pd.read_excel('rfid_log.xlsx')
        print(f"Initial data loaded. Rows: {len(df)}")
        
        # 2. Check required columns
        required_columns = ['Due Date', 'Entry Date', 'Exit Date', 'TPM Category', 'Trolley Name']
        missing_cols = [col for col in required_columns if col not in df.columns]
        if missing_cols:
            print(f"Missing columns: {missing_cols}")
            return jsonify({'error': f'Missing required columns: {missing_cols}'}), 400

        # 3. Parse dates with debugging
        date_columns = ['Due Date', 'Entry Date', 'Exit Date']
        for col in date_columns:
            before = df[col].notna().sum()
            df[col] = pd.to_datetime(df[col], errors='coerce')
            after = df[col].notna().sum()
            print(f"Column {col}: Before parsing {before} valid, after {after} valid dates")
            
        # 4. Data cleaning
        df['TPM Category'] = df['TPM Category'].astype(str).str.strip().str.lower()
        df['Trolley Name'] = df['Trolley Name'].astype(str)
        df['Trolley Type'] = df['Trolley Name'].str.replace(r'\d+', '', regex=True).str.strip()
        
        # Debug: Show unique trolley types
        print(f"Unique trolley types found: {df['Trolley Type'].unique()}")

        # 5. Current month filter
        today = pd.Timestamp.now()
        current_month = today.month
        current_year = today.year
        print(f"Filtering for month: {current_month}/{current_year}")

        # 6. Filter due trolleys (matching the other function's logic)
        due_mask = (
            (df['TPM Category'] != 'repair') &
            (df['Due Date'].notna()) &
            (df['Due Date'].dt.month == current_month) &
            (df['Due Date'].dt.year == current_year)
        )
        due_df = df[due_mask][['Trolley Name', 'Trolley Type', 'Due Date']].drop_duplicates()
        print(f"Found {len(due_df)} due trolleys after initial filtering")

        # 7. Check completions (matching the other function's 7-day window logic)
        def is_completed(row):
            completion_mask = (
                (df['Trolley Name'] == row['Trolley Name']) &
                (df['TPM Category'] != 'repair') &
                (df['Exit Date'] >= (row['Due Date'] - pd.Timedelta(days=7))) &
                (df['Exit Date'] <= today)
            )
            return df[completion_mask].shape[0] > 0

        due_df['Completed'] = due_df.apply(is_completed, axis=1)
        due_df = due_df[~due_df['Completed']]
        print(f"Completion check done. Completed: {due_df['Completed'].sum()}, Pending: {len(due_df) - due_df['Completed'].sum()}")

        # 8. Group by trolley type
        # 8. Group by trolley type
        if not due_df.empty:
            result = due_df.groupby('Trolley Type').agg(
                Total_Due=('Trolley Name', 'count'),
                Completed_Count=('Completed', 'sum'),
                Earliest_Due_Date=('Due Date', 'min')
            ).reset_index()

            result['Due_Count'] = result['Total_Due'] - result['Completed_Count']

            # Keep raw datetime for sorting before formatting
            result['Sort_Due_Date'] = result['Earliest_Due_Date']

            # Format for display only
            result['Earliest_Due_Date'] = result['Earliest_Due_Date'].dt.strftime('%Y-%m-%d')

        else:
            print("No due trolleys found for current month")

            # Create zero-entry DataFrame so all buttons still appear
            result = pd.DataFrame(columns=[
                'Trolley Type', 'Total_Due', 'Completed_Count',
                'Earliest_Due_Date', 'Due_Count', 'Sort_Due_Date'
            ])

            # Add all trolley types with default values
            for trolley_type in df['Trolley Type'].unique():
                result = pd.concat([
                    result,
                    pd.DataFrame([{
                        'Trolley Type': trolley_type,
                        'Total_Due': 0,
                        'Completed_Count': 0,
                        'Earliest_Due_Date': '',
                        'Due_Count': 0,
                        'Sort_Due_Date': pd.NaT
                    }])
                ], ignore_index=True)

        # 9. Ensure all trolley types are represented
        all_types = pd.DataFrame(df['Trolley Type'].unique(), columns=['Trolley Type'])
        final = pd.merge(all_types, result, on='Trolley Type', how='left')
        final['Sort_Due_Date'] = pd.to_datetime(final['Sort_Due_Date'], errors='coerce')

        
        # Fill NA values
        final['Due_Count'] = final['Due_Count'].fillna(0).astype(int)
        final['Earliest_Due_Date'] = final['Earliest_Due_Date'].fillna('')
        final['Total_Due'] = final['Total_Due'].fillna(0).astype(int)
        final['Completed_Count'] = final['Completed_Count'].fillna(0).astype(int)

        # 10. Final output
        final_output = final[['Trolley Type', 'Earliest_Due_Date', 'Due_Count']]
        final_output = final[['Trolley Type', 'Earliest_Due_Date', 'Due_Count', 'Sort_Due_Date']]
        final_output = final_output.sort_values(['Sort_Due_Date', 'Due_Count'], ascending=[True, False])


        
        # Convert all NumPy/pandas types to native Python types
        result_data = []
        # 🚫 Remove 'unknown trolley' entries
        final_output = final_output[final_output['Trolley Type'].str.lower() != 'unknown trolley']

        for _, row in final_output.iterrows():
            result_data.append({
                'Trolley Type': str(row['Trolley Type']),
                'Earliest_Due_Date': str(row['Earliest_Due_Date']) if pd.notna(row['Earliest_Due_Date']) else '',
                'Due_Count': int(row['Due_Count'])
            })

        
        print("Final output ready for JSON:")
        print(result_data)
        
        return jsonify({
            'success': True,
            'timestamp': pd.Timestamp.now().isoformat(),
            'data': result_data
        })

    except Exception as e:
        print(f"Error occurred: {str(e)}")
        return jsonify({
            'success': False,
            'error': str(e),
            'timestamp': pd.Timestamp.now().isoformat()
        }), 500
    
@app.route('/detailed_view')  # Add this route
def detailed_view():
    return render_template('detailed_view.html')

@app.route('/dashboard', methods=['GET'])
def show_dashboard():
    try:
        df = pd.read_excel('rfid_log.xlsx')

        df_repair_extra = pd.read_excel('C:/Users/TANSAM-2/Downloads/kitkart/kitkart/REPAIR_LOG_LOCAL.xlsx')
        df_repair_extra.columns = [col.strip() for col in df_repair_extra.columns]

        # Validate required columns
        required_columns_repair = {'zone', 'trolley number', 'concern','completion time'}
        if not required_columns_repair.issubset(df_repair_extra.columns):
            return f"Error: Missing columns in repair_only.xlsx: {required_columns_repair - set(df_repair_extra.columns)}"

        # Step 1: Map long zone names to short codes
        zone_mapping = {
            'DOOR SUB': 'DS', 'TRIM B LH': 'TBLH', 'TRIM B RH': 'TBRH',
            'TRIM A LH': 'TALH', 'TRIM A RH': 'TARH','CHASSIS TRIM':'CT'
        }

        # Map long names to short codes
        df_repair_extra['zone'] = df_repair_extra['zone'].str.strip().map(zone_mapping)

        # Drop any unmapped zones
        df_repair_extra = df_repair_extra.dropna(subset=['zone'])

        # Format trolley number
        df_repair_extra['trolley number'] = df_repair_extra['trolley number'].astype(str).str.zfill(2)

        # Generate Trolley Name
        df_repair_extra['Trolley Name'] = df_repair_extra['zone'] + df_repair_extra['trolley number']

        # Rename columns
        df_repair_extra.rename(columns={'concern': 'Check Point'}, inplace=True)

        # Fill required columns to match df
        df_repair_extra['TPM Category'] = 'Repair'

        if 'completion time' in df_repair_extra.columns:
            df_repair_extra['completion time'] = pd.to_datetime(df_repair_extra['completion time'], errors='coerce')
            df_repair_extra['Exit Date'] = df_repair_extra['completion time'].dt.normalize()
            df_repair_extra['Exit Time'] = df_repair_extra['completion time'].dt.time

        for col in ['Previous Completed Date', 'Due Date', 'Entry Date', 'Entry Time', 'Exit Date', 'Exit Time', 'UID', 'Concern']:
            if col not in df_repair_extra.columns:
                df_repair_extra[col] = pd.NaT if 'Date' in col or 'Time' in col else None

        # Merge with main DataFrame
        df = pd.concat([df, df_repair_extra], ignore_index=True)
        
        print("Repair rows with Exit Date:")
        print(df[(df['TPM Category'] == 'Repair') & (df['Exit Date'].notna())][
                  ['Trolley Name', 'Exit Date', 'TPM Category']])

        # Fix: ensure date columns are clean
        df['Previous Completed Date'] = pd.to_datetime(df['Previous Completed Date'], errors='coerce')
        df['Due Date'] = pd.to_datetime(df['Due Date'], errors='coerce')
        df['Entry Date'] = pd.to_datetime(df['Entry Date'], errors='coerce')
        df['Exit Date'] = pd.to_datetime(df['Exit Date'], errors='coerce')

        # Check required columns
        required_columns = {'Previous Completed Date', 'UID', 'Due Date', 'Trolley Name', 'Entry Date', 'Entry Time','TPM Category',
                            'Exit Date', 'Exit Time', 'Concern'}
        if not required_columns.issubset(df.columns):
            return f"Error: Required columns not found in the Excel file. Missing: {required_columns - set(df.columns)}"

        # Extract trolley type
        df['Trolley Type'] = df['Trolley Name'].str.replace(r'\d+', '', regex=True).str.strip()
        trolley_types = df['Trolley Type'].unique()

        # ========== CORRECTED: Monthly Plan/Actual Calculation ==========
        
        # Plan: Count of unique trolleys scheduled for maintenance each month (based on Due Date)
        # ========== CORRECTED: Monthly Plan/Actual Calculation (excluding Repair) ==========

# Exclude repair records
        df_non_repair = df[df['TPM Category'].str.strip().str.lower() != 'repair']

        # Plan: Count of unique trolleys scheduled for maintenance each month (based on Due Date)
        monthly_plan = (
            df_non_repair
            .dropna(subset=['Due Date'])
            .groupby([df_non_repair['Due Date'].dt.to_period('M').astype(str), 'Trolley Type'])
            ['Trolley Name']
            .nunique()
            .reset_index(name='Plan')
        )
        monthly_plan.rename(columns={'Due Date': 'Month_Year'}, inplace=True)

        # Actual: Count of unique trolleys actually completed each month (based on Exit Date)
        completed_df = df_non_repair[df_non_repair['Exit Date'].notna()]
        monthly_actual = (
            completed_df
            .groupby([completed_df['Exit Date'].dt.to_period('M').astype(str), 'Trolley Type'])
            ['Trolley Name']
            .nunique()
            .reset_index(name='Actual')
        )
        monthly_actual.rename(columns={'Exit Date': 'Month_Year'}, inplace=True)


        # Merge plan and actual data
        monthly_data = pd.merge(
            monthly_plan,
            monthly_actual,
            how='outer',
            on=['Month_Year', 'Trolley Type']
        )

        # Fill missing values with 0
        monthly_data['Plan'] = monthly_data['Plan'].fillna(0)
        monthly_data['Actual'] = monthly_data['Actual'].fillna(0)

        # Convert to proper date format for display
        monthly_data['Month_Date'] = pd.to_datetime(monthly_data['Month_Year'], format='%Y-%m')
        monthly_data['Month'] = monthly_data['Month_Date'].dt.strftime('%B %Y')
        monthly_data['Month_Num'] = monthly_data['Month_Date'].dt.month
        monthly_data['Year'] = monthly_data['Month_Date'].dt.year


        monthly_data = monthly_data[~(
            ((monthly_data['Plan'] == 0) & (monthly_data['Actual'] == 0)) |  # Both zero
            (monthly_data['Plan'] == 0)  # Plan is zero (regardless of Actual)
        )]

        # MODIFICATION: For August, force Actual to equal Plan (if you still need this)
        #august_mask = monthly_data['Month_Num'] == 8
        #monthly_data.loc[august_mask, 'Actual'] = monthly_data.loc[august_mask, 'Plan']

        monthly_data = monthly_data.sort_values(['Year', 'Month_Num'])
        
        # Keep only necessary columns
        monthly_data = monthly_data[['Month', 'Trolley Type', 'Plan', 'Actual', 'Month_Num', 'Year']]

        # ========== END OF CORRECTED PLAN/ACTUAL CALCULATION ==========

        # 2. Duration Calculation
        df_datetime = df.dropna(subset=['Entry Date', 'Entry Time', 'Exit Date', 'Exit Time']).copy()
        df_datetime['Entry DateTime'] = pd.to_datetime(
            df_datetime['Entry Date'].astype(str) + ' ' + df_datetime['Entry Time'].astype(str), errors='coerce')
        df_datetime['Exit DateTime'] = pd.to_datetime(
            df_datetime['Exit Date'].astype(str) + ' ' + df_datetime['Exit Time'].astype(str), errors='coerce')
        df_datetime = df_datetime.dropna(subset=['Entry DateTime', 'Exit DateTime'])
        df_datetime['Duration_Minutes'] = (df_datetime['Exit DateTime'] - df_datetime[
            'Entry DateTime']).dt.total_seconds() / 60
        duration_by_trolley = df_datetime.groupby('Trolley Name')['Duration_Minutes'].max().sort_values(ascending=False)
        df_invalid_duration = df_datetime[df_datetime['Duration_Minutes'] < 0]
        print("Invalid Duration Entries (Negative Duration):")
        print(df_invalid_duration[['Trolley Name', 'Entry DateTime', 'Exit DateTime', 'Duration_Minutes']])
        
        # 3. Concern Calculation
        concern_chart_by_type = {}
        if 'TPM Category' in df.columns and 'Check Point' in df.columns:
            concern_df = df[df['TPM Category'].str.strip().str.lower() == 'repair']
            for trolley_type in trolley_types:
                type_df = concern_df[concern_df['Trolley Type'] == trolley_type]
                concern_counter = {}
                for concerns in type_df['Check Point'].dropna():
                    items = [c.strip().capitalize() for c in concerns.split(',') if c.strip()]
                    for item in items:
                        concern_counter[item] = concern_counter.get(item, 0) + 1
                if concern_counter:
                    concern_chart_by_type[trolley_type] = concern_counter

        # 4. Repair Calculation
        repair_chart_data_by_type = {}
        if 'TPM Category' in df.columns:
            repair_df = df[df['TPM Category'].str.strip().str.lower() == 'repair']
            for trolley_type in trolley_types:
                filtered = repair_df[repair_df['Trolley Type'] == trolley_type]
                grouped = (
                    filtered.groupby('Trolley Name')
                    .size()
                    .sort_values(ascending=False)
                    .reset_index(name='Repair Count')
                )
                repair_chart_data_by_type[trolley_type] = {
                    'labels': grouped['Trolley Name'].tolist(),
                    'counts': grouped['Repair Count'].tolist()
                }

        # Group data by trolley type for each chart
        trolley_charts = {}
        duration_chart_by_type = {}
        current_month_plan_by_type = {}

        for trolley in trolley_types:
            # Monthly chart with CORRECTED data
            trolley_data = monthly_data[monthly_data['Trolley Type'] == trolley]
            trolley_charts[trolley] = {
                'labels': trolley_data['Month'].tolist(),
                'plan': trolley_data['Plan'].astype(int).tolist(),
                'actual': trolley_data['Actual'].astype(int).tolist()
            }

            # Duration chart
            matching_trolleys = df_datetime[df_datetime['Trolley Type'] == trolley]
            grouped = matching_trolleys.groupby('Trolley Name')['Duration_Minutes'].max().sort_values(ascending=False)
            duration_chart_by_type[trolley] = {
                'labels': grouped.index.tolist(),
                'durations': grouped.round(2).tolist()
            }

        # Current month plan calculation
        today = pd.Timestamp.today().normalize()
        current_month = today.month
        current_year = today.year

        current_month_plan = df[
            (df['Due Date'].dt.month == current_month) &
            (df['Due Date'].dt.year == current_year)
        ].copy()
        
        current_month_plan = current_month_plan[current_month_plan['TPM Category'] != 'Repair']
        df_filtered = df[df['TPM Category'] != 'Repair']  
        current_month_plan_by_type = {}
        current_month_summary_by_type = {}
        
        for trolley_type in trolley_types:
            records = []
            trolley_group = current_month_plan[current_month_plan['Trolley Type'] == trolley_type]
            
            for trolley_name, group in trolley_group.groupby('Trolley Name'):
                # Always use the PLANNED maintenance record as base
                planned_record = group.sort_values('Due Date').iloc[0]
                record = {
                    'Trolley Name': trolley_name,
                    'Previous Completed Date': planned_record['Previous Completed Date'].strftime('%Y-%m-%d') 
                                            if pd.notna(planned_record['Previous Completed Date']) else 'Never',
                    'Days Left': (planned_record['Due Date'] - today).days,
                    'Due Date': planned_record['Due Date'].strftime('%Y-%m-%d'),
                    'Status': 'Pending'  # Default
                }

                # Check for completions within a reasonable window
                completion_mask = (
                    (df_filtered['Trolley Name'] == trolley_name) &
                    (df_filtered['Exit Date'] >= planned_record['Due Date'] - pd.Timedelta(days=7)) &  
                    (df_filtered['Exit Date'] <= today)  # Must be completed by now
                )
                completions = df_filtered[completion_mask]
                
                if not completions.empty:
                    latest_completion = completions.sort_values('Exit Date', ascending=False).iloc[0]
                    days_delayed = (latest_completion['Exit Date'] - planned_record['Due Date']).days
                    record['Status'] = 'Completed on time' if days_delayed <= 0 else f'Completed (Delayed by {days_delayed} days)'
                
                records.append(record)
            
            current_month_plan_by_type[trolley_type] = records
            on_time = sum(1 for r in records if r['Status'] == 'Completed on time')
            delayed = sum(1 for r in records if 'Delayed' in r['Status'])
            overdue = sum(1 for r in records if r['Status'] == 'Pending' and pd.to_datetime(r['Due Date']) < today)

            current_month_summary_by_type[trolley_type] = {
                'on_time': on_time,
                'delayed': delayed,
                'overdue': overdue
            }

        # Current month counts for TPM categories
        now = datetime.now()
        current_month = now.month
        print(current_month)
        current_year = now.year

        df['Exit Date'] = pd.to_datetime(df['Exit Date'], errors='coerce')
        df_current_month = df[
            (df['Exit Date'].dt.month == current_month) &
            (df['Exit Date'].dt.year == current_year)
            ]
        
        # Count TPM Categories
        repair_count = df_current_month[df_current_month['TPM Category'].str.lower() == 'repair'].shape[0]
        print(repair_count)
        primary_check_count = df_current_month[df_current_month['TPM Category'].str.lower() == 'primary check'].shape[0]
        print(primary_check_count)
        complete_check_count = df_current_month[df_current_month['TPM Category'].str.lower() == 'complete check'].shape[0]
        print(complete_check_count)

        # Return with corrected data
        return render_template('dashboard.html',
                               trolley_charts=trolley_charts,
                               current_month_summary_by_type=current_month_summary_by_type,
                               trolley_types=trolley_types,
                               current_month_plan_by_type=current_month_plan_by_type,
                               duration_chart=duration_chart_by_type,
                               repair_chart=repair_chart_data_by_type,
                               concern_chart=concern_chart_by_type,
                               repair_count=repair_count,
                               primary_check_count=primary_check_count,
                               complete_check_count=complete_check_count
                               )

    except Exception as e:
        return f"An error occurred: {str(e)}"
    
@app.route('/api/all-zones')
def get_all_zones():
    """API endpoint to get list of all zones"""
    try:
        zones_info = zone_calculator.get_all_zones()
        return jsonify(zones_info)  # Remove the 'zones' key wrapper
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/zone-history/<zone>')
def get_zone_history(zone):
    """API endpoint to get zone trolley history"""
    try:
        result = zone_calculator.get_zone_trolley_history(zone)
        return jsonify(result)
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/trolley-details/<zone>/<trolley_name>')
def get_trolley_details(zone, trolley_name):
    """API endpoint to get detailed trolley history"""
    try:
        result = zone_calculator.get_trolley_detailed_history(zone, trolley_name)  # Make sure this matches
        return jsonify(result)
    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/api/debug-trolley/<zone>/<trolley_name>')
def debug_trolley(zone, trolley_name):
    """Debug endpoint to see trolley data structure"""
    try:
        df = zone_calculator.load_and_prepare_data()
        trolley_data = df[
            (df['Trolley Type'] == zone) & 
            (df['Trolley Name'] == trolley_name)
        ].copy()
        
        debug_info = {
            'zone': zone,
            'trolley_name': trolley_name,
            'total_records': len(trolley_data),
            'columns': trolley_data.columns.tolist(),
            'sample_data': []
        }
        
        # Show first few records with their structure
        for i, (_, record) in enumerate(trolley_data.head(3).iterrows()):
            sample_record = {}
            for col in trolley_data.columns:
                value = record[col]
                sample_record[col] = {
                    'value': str(value) if pd.notna(value) else 'NaN',
                    'type': type(value).__name__
                }
            debug_info['sample_data'].append(sample_record)
        
        return jsonify(debug_info)
        
    except Exception as e:
        return jsonify({'error': str(e)}), 500

df_user = pd.read_excel('USERNAME.xlsx')
df_user['RFID'] = df_user['RFID'].astype(str).str.strip()
df_user['NAME'] = df_user['NAME'].astype(str).str.strip()
USER_RFID_MAPPING = dict(zip(df_user['RFID'], df_user['NAME']))

@app.route('/get_username/<rfid>', methods=['GET'])
def get_username(rfid):
    rfid = str(rfid).strip()
    user_name = USER_RFID_MAPPING.get(rfid, rfid)
    return jsonify({'user_name': user_name})


drive_file_path = r"C:/Users/TANSAM-2/Downloads/Trolley Concern Report(1-10).xlsx"
local_file_path = r"C:/Users/TANSAM-2/Downloads/kitkart/kitkart/REPAIR_LOG_LOCAL.xlsx"


def load_first_nonempty_sheet(file_path):
    with pd.ExcelFile(file_path, engine='openpyxl') as xls:
        for sheet in xls.sheet_names:
            df = pd.read_excel(xls, sheet_name=sheet, engine='openpyxl')
            if not df.empty:
                print(f"✅ Loaded sheet: {sheet} → {len(df)} rows, {len(df.columns)} columns")
                print("Columns:", df.columns.tolist())
                return df
    print("❌ No non-empty sheets found in Drive file")
    return pd.DataFrame()

def normalize_columns(df):
    df.columns = [col.strip().lower() for col in df.columns]
    return df
import os
print("Exists?", os.path.exists(local_file_path))

def sync_drive_to_local():
    try:
        time.sleep(2)  # Wait for OneDrive to fully sync

        drive_df = load_first_nonempty_sheet(drive_file_path)
        if drive_df.empty:
            print("❌ Drive file has no usable data")
            return
        drive_df = normalize_columns(drive_df)

        if not os.path.exists(local_file_path):
            drive_df.to_excel(local_file_path, index=False, engine='openpyxl')
            print("✅ Local file created from Drive file")
        else:
            local_df = pd.read_excel(local_file_path, engine='openpyxl')
            local_df = normalize_columns(local_df)

            print("🔷 DRIVE FILE COLUMNS:", drive_df.columns.tolist())
            print("🔶 LOCAL FILE COLUMNS:", local_df.columns.tolist())

            if 'id' not in drive_df.columns or 'id' not in local_df.columns:
                print("❌ 'id' column not found in one of the files (even after normalization)")
                return

            # Ensure 'id' column is treated as string for comparison
            drive_df['id'] = drive_df['id'].astype(str)
            local_df['id'] = local_df['id'].astype(str)

            print(f"🆔 Drive IDs sample: {drive_df['id'].head(3).tolist()}")
            print(f"🆔 Local IDs sample: {local_df['id'].head(3).tolist()}")

            # Find new rows in Drive file not in Local
            new_rows = drive_df[~drive_df['id'].isin(local_df['id'])]
            print(f"🔍 Found {len(new_rows)} new rows to sync")

            if not new_rows.empty:
                combined_df = pd.concat([local_df, new_rows], ignore_index=True)
                print("💾 Attempting to save updated local file...")
                combined_df.to_excel(local_file_path, index=False, engine='openpyxl')
                print("✅ Sync complete and file saved")
            else:
                print("ℹ️ No new data to sync")

    except Exception as e:
        print(f"❌ Sync failed: {str(e)}")



@app.route('/repair-log')
def repair_log():
    try:
        print("STEP 1: Syncing...")
        sync_drive_to_local()

        local_file_path = 'D:/kitkart/kitkart/REPAIR_LOG_LOCAL.xlsx'
        print("STEP 2: File exists?", os.path.exists(local_file_path))

        df = pd.read_excel(local_file_path, engine='openpyxl')
        print("STEP 3: Excel loaded. Shape:", df.shape)

        # Dropping unwanted columns
        df = df.drop(columns=['email', 'name1', 'concern description', 'zone2', 'zone1'], errors='ignore')
        print("STEP 4: Columns dropped.")

        # Capitalizing column names
        df.columns = [col.capitalize() for col in df.columns]
        print("STEP 5: Columns capitalized.")

        # Fill missing values
        for col in ['Action taken by', 'Action time', 'Action status']:
            if col in df.columns:
                df[col] = df[col].fillna('')
        print("STEP 6: Missing values handled.")

        df['Action'] = ''
        print("STEP 7: Action column added.")

        print("STEP 8: Rendering template...")
        return render_template('repair_log.html', data=df.to_dict(orient='records'), datetime=datetime)

    except Exception as e:
        import traceback
        print("ERROR IN /repair-log:", e)
        traceback.print_exc()
        return "An internal error occurred. Please check logs.", 500



@app.route('/submit-action', methods=['POST'])
def submit_action():
    try:
        # Read Excel with all columns as string
        df = pd.read_excel(local_file_path, dtype=str, engine='openpyxl')
        # Normalize columns: strip spaces and lowercase
        df.columns = [col.strip().lower() for col in df.columns]

        # Get form inputs
        record_id = request.form.get('record_id', '').strip()
        username = request.form.get('user_name', '').strip()
        action_taken = request.form.get('action_taken', '').strip()

        if not record_id or not username or not action_taken:
            return "Missing data", 400

        if not record_id.isdigit():
            return "Invalid record ID format", 400

        # Check if 'id' column exists
        if 'id' not in df.columns:
            return "'id' column not found in Excel", 500

        # Normalize id column values to string ints for matching
        df['id'] = pd.to_numeric(df['id'], errors='coerce').fillna(0).astype(int).astype(str)

        record_id_str = str(int(record_id))  # ensure string int

        row = df[df['id'] == record_id_str]
        if row.empty:
            return f"Record with ID {record_id} not found.", 404

        index = row.index[0]
        action_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        # Ensure action columns exist
        for col in ['action taken by', 'action time', 'action status']:
            if col not in df.columns:
                df[col] = ""
            df[col] = df[col].astype(str)

        df.at[index, 'action taken by'] = username
        df.at[index, 'action time'] = action_time
        df.at[index, 'action status'] = action_taken

        df.to_excel(local_file_path, index=False, engine='openpyxl')
        print(f"✔ Action saved for ID {record_id} and file saved at {local_file_path}")
        return redirect(url_for('repair_log'))

    except Exception as e:
        print(f"❌ Error occurred in submit_action: {e}")
        return f"An error occurred: {e}", 500


json_tracker_path = 'alerted_trolleys.json'

# Initialize tracker file if it doesn't exist
if not os.path.exists(json_tracker_path):
    with open(json_tracker_path, 'w') as f:
        json.dump({}, f)


def check_trolley_actions_and_send_email():
    # Load previously alerted trolleys
    with open(json_tracker_path, 'r') as f:
        alerted_trolleys = json.load(f)  # Format: { "TROLLEY001": { "2024-06-01": ["7", "10"] } }

    # Load Excel data
    df = pd.read_excel(local_file_path, engine='openpyxl')
    df['completion time'] = pd.to_datetime(df['completion time'], errors='coerce')
    df['action time'] = pd.to_datetime(df['action time'], errors='coerce')

    today = datetime.now()
    alert_days = [0,7, 10,12, 15]
    inactive_alerts = []
    alerts_to_save = {}  # Format: { trolley_name: { comp_date_str: [days] } }

    for _, row in df.iterrows():
        comp_time = row['completion time']
        action_time = row['action time']
        trolley_name = str(row.get('trolley number', 'Unknown Trolley')).strip()

        if pd.isna(comp_time):
            continue

        comp_date_str = comp_time.strftime("%Y-%m-%d")

        for day in alert_days:
            due_date = comp_time + timedelta(days=day)
            day_str = str(day)

            already_alerted = (
                trolley_name in alerted_trolleys and
                comp_date_str in alerted_trolleys[trolley_name] and
                day_str in alerted_trolleys[trolley_name][comp_date_str]
            )

            action_delayed = pd.isna(action_time) or action_time > due_date

            if not already_alerted and action_delayed and today >= due_date:
                inactive_alerts.append((row, day))
                alerts_to_save.setdefault(trolley_name, {}).setdefault(comp_date_str, []).append(day_str)

    if not inactive_alerts:
        print("No new trolley alerts to send.")
        return

    # Build HTML email content
    html_rows = ""
    for row, day in inactive_alerts:
        trolley = row.get('trolley number', 'Unknown Trolley')
        concern = row.get('concern', 'No concern provided')
        comp_time = row.get('completion time', 'Unknown Date')
        zone = row.get('zone','Unknown Zone')
        html_rows += f"""
            <tr>
                <td>{zone}</td> 
                <td>{trolley}</td>
                <td>{concern}</td>
                <td>{comp_time.strftime('%Y-%m-%d')}</td>
                <td>{day} days</td>
            </tr>
        """

    html_content = f"""
    <html>
      <body>
        <h2 style="color: #004080;">Trim & Chassis Trolley TPM Alert</h2>
        <p>The following trolleys have not received action within the required timeframe:</p>
        <table border="1" cellpadding="8" cellspacing="0" style="border-collapse: collapse; font-family: Arial;">
          <thead style="background-color: #f2f2f2;">
            <tr>
              <th>Zone</th>
              <th>Trolley Name</th>
              <th>Concern</th>
              <th>Completion Date</th>
              <th>Delay</th>
            </tr>
          </thead>
          <tbody>
            {html_rows}
          </tbody>
        </table>
        <p style="margin-top: 20px;">Please take the necessary action.</p>
      </body>
    </html>
    """

    # Email setup
    subject = "Alert: Trolleys Pending Action (TPM Notification)"
    sender_email = "trimchasistrolleytpmalert@gmail.com"
    receiver_email = ["saravanan.rajagopal@rnaipl.com","ajith.nadiger@rnaipl.com","seshanjai@gmail.com"]  # Or use a list for multiple recipients
    password = "cyqd dpvx jmjl xtbb"  # Use env var in production

    # Create email message
    msg = MIMEMultipart("alternative")
    msg['Subject'] = subject
    msg['From'] = 'Trim & Chassis Trolley TPM Alert <trimchasistrolleytpmalert@gmail.com>'

    msg['To'] = ', '.join(receiver_email)
    msg.attach(MIMEText(html_content, "html"))

    # Send email
    try:
        with smtplib.SMTP('smtp.gmail.com', 587) as server:
            server.starttls()
            server.login(sender_email, password)
            server.sendmail(sender_email, receiver_email, msg.as_string())
        print("Alert email sent successfully.")

        # Save new alerts
        for trolley, date_days_map in alerts_to_save.items():
            if trolley not in alerted_trolleys:
                alerted_trolleys[trolley] = {}
            for date_str, days in date_days_map.items():
                if date_str not in alerted_trolleys[trolley]:
                    alerted_trolleys[trolley][date_str] = []
                for day in days:
                    if day not in alerted_trolleys[trolley][date_str]:
                        alerted_trolleys[trolley][date_str].append(day)

        with open(json_tracker_path, 'w') as f:
            json.dump(alerted_trolleys, f, indent=2)

    except Exception as e:
        print(f"Failed to send email: {e}")


# Run the function
#check_trolley_actions_and_send_email()

if __name__ == '__main__':
    create_excel_file()
    create_backup_excel_file()
    backup_all()
    threading.Thread(target=start_socket_server, daemon=True).start()
    threading.Thread(target=check_due_dates, daemon=True).start()
    time.sleep(1)  # Give Flask a second to start
    webbrowser.open("http://localhost:5000")  # Open app in browser
    app.run(host="0.0.0.0", port=5000, debug=True)

