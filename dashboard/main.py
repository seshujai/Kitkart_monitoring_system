from collections import defaultdict
from flask import Flask, render_template, redirect, request, flash, jsonify,send_file
import json
from pathlib import Path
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

app = Flask(__name__)
app.secret_key = "your_secret_key"

EXCEL_FILE = "rfid_log.xlsx"

df_uid = pd.read_excel('UID NUMBER.xlsx')
UID_TROLLEY_MAPPING = dict(zip(df_uid['UID'].astype(str), df_uid['Trolley ID']))


df_user = pd.read_excel('USERNAME.xlsx')
USER_RFID_MAPPING = dict(zip(df_user['RFID'].astype(str), df_user['NAME']))



EMAIL_ADDRESS = 'praveen1996.pg@gmail.com'
EMAIL_PASSWORD = 'zdgo dviy hgao qdhi'
RECIPIENT_EMAILS = ['seshanjai@gmail.com']

HOST = "0.0.0.0"
PORT = 9000
clients = {'sockets': [], 'lock': threading.Lock()}


@app.route('/download_excel')
def download_excel():
    return send_file(EXCEL_FILE, as_attachment=True)



EXCEL_FILE = "rfid_log.xlsx"
def create_excel_file():
    if not os.path.exists(EXCEL_FILE):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "RFID Log"
        ws.append([
            "Auto-ID", "UID", "Entry Date", "Trolley Name", "Entry Time", "Exit Date", "Exit Time",
            "TPM Category", "Due Date", "User Name",
            "Previous Completed Date", "Trolley Category", "Action Taken", "Check Point","concern"
        ])
        wb.save(EXCEL_FILE)
        print("Created new Excel file with 13 columns.")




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



@app.route('/records', methods=['GET', 'POST'])
def edit_record():
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb.active

    records = []
    today = datetime.now().date()

    for row in ws.iter_rows(min_row=2, values_only=False):
        row = list(row) + [None] * (13 - len(row))  # Ensure 13 columns
        record_id = row[0].value
        uid = row[1].value  # UID is now the second column

        entry_date = row[2].value

        due_date_cell = row[8].value

        # Parse due date without setting it automatically
        if isinstance(due_date_cell, str):
            try:
                due_date_obj = datetime.strptime(due_date_cell, '%Y-%m-%d').date()
            except ValueError:
                due_date_obj = None
        elif isinstance(due_date_cell, datetime):
            due_date_obj = due_date_cell.date()
        else:
            due_date_obj = due_date_cell

        # Calculate days left
        if due_date_obj and due_date_obj >= today:
            days_left = (due_date_obj - today).days
        else:
            days_left = None

        records.append({
            'record_id': record_id,
            'uid': uid,
            'entry_date': entry_date.strftime('%Y-%m-%d') if isinstance(entry_date, (datetime, date)) else entry_date,
            'trolley_name': row[3].value,

            'entry_time': row[4].value,
            'exit_date': row[5].value.strftime('%Y-%m-%d') if isinstance(row[5].value, (datetime, date)) else row[
                5].value,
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

        return redirect('/records')
    records.sort(key=lambda x: int(x['record_id']) if x['record_id'] is not None else 0, reverse=True)

    return render_template("records.html", records=records)


def find_record_by_auto_id(ws, auto_id):
    for row in ws.iter_rows(min_row=2):
        if row[0].value == auto_id:
            return row
    return None


def get_latest_check_record(ws, uid, exclude_auto_id=None):
    latest_record = None
    latest_date = date.min
    latest_remark = None

    for row in ws.iter_rows(min_row=2):
        if row[1].value == uid and (exclude_auto_id is None or row[0].value != exclude_auto_id):
            remark = str(row[7].value).lower() if row[7].value else ""

            if remark in ['primary check', 'complete check','complete check for synchro']:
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
    if latest_remark == 'primary check':
        next_check_type = 'complete check'
    elif latest_remark == 'complete check':
        next_check_type = 'primary check'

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
            # Trolley category is already assigned; keep the existing value
            trolley_category = latest_check_record[11].value
        else:
            # Use submitted value only if editing is allowed
            trolley_category = request.form.get('trolley_category') or ''
        # User-selected trolley type
        remarks_input = request.form['TPM Category'].lower()


        # Safely handle potential None values in check_points, concerns, and actions_taken
        check_points = request.form.getlist('check_points[]') or []
        concerns = request.form.getlist('concerns[]') or []
        actions_taken = request.form.getlist('actions_taken[]') or []

        user_name = request.form['user_name']

        exit_datetime = datetime.now()
        exit_date = exit_datetime.date().strftime('%Y-%m-%d')
        exit_time = exit_datetime.time().strftime('%H:%M:%S')

        # Convert concerns list to formatted string for Excel
        concern_data = ', '.join([c.strip() for c in concerns])

        # Save to Excel
        record_row[12].value = ', '.join([at.strip() for at in actions_taken])  # Action Taken column
        record_row[13].value = ', '.join([cp.strip() for cp in check_points])  # Check Point column

        # Update static fields
        record_row[11].value = trolley_category  # Column D: Trolley (can be updated)
        record_row[13].value = ', '.join([cp.strip() for cp in check_points])  # Check Point column
        if len(record_row) > 14:
            record_row[14].value = concern_data

        record_row[9].value = user_name
        record_row[6].value = exit_date
        record_row[5].value = exit_time

        # Handle trolley category (column K) - Preserve original for repairs
        if remarks_input == 'repair' and latest_check_record:
            # For repairs, keep the original trolley category from the check record
            record_row[11].value = latest_check_record[11].value  # Original trolley category
        else:
            # For checks, update trolley category with user input
            record_row[11].value = trolley_category

        # Handle remarks and due dates
        record_row[7].value = remarks_input
        print(remarks_input)

        if remarks_input in ['primary check', 'complete check','complete check for synchro']:
            previous_completed_date_input = request.form.get('previous_completed_date')
            try:
                completed_date = datetime.strptime(previous_completed_date_input, '%Y-%m-%d').date()
            except ValueError:
                flash("Invalid date format for Previous Completed Date.")
                return redirect(request.url)

            if remarks_input == 'primary check':
                due_date = completed_date + timedelta(days=90)
            elif remarks_input == 'complete check':
                due_date = completed_date + timedelta(days=90)
            elif remarks_input == 'complete check for synchro':
                due_date = completed_date + timedelta(days=180)

            record_row[8].value = due_date.strftime('%Y-%m-%d')
            record_row[10].value = completed_date.strftime('%Y-%m-%d')

        elif remarks_input == 'repair':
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
    try:
        while True:
            data = client_socket.recv(4096)

            if not data:
                break

            uid = data.hex().upper().strip()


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


def send_email(uid, trolleys_due):
    subject = f"Due Date Notification for UID {uid}"
    body = f"Dear User,\n\nThe following trolleys are due soon:\n"
    for trolley_name, days_left in trolleys_due:
        body += f"- Trolley {trolley_name}: Due in {days_left} days\n"
    body += "\nPlease take necessary actions.\n\nBest regards,\nYour KITKART TEAM"

    msg = MIMEMultipart()
    msg['From'] = EMAIL_ADDRESS
    msg['To'] = ', '.join(RECIPIENT_EMAILS)
    msg['Subject'] = subject
    msg.attach(MIMEText(body, 'plain'))

    try:
        with smtplib.SMTP('smtp.gmail.com', 587) as server:
            server.starttls()
            server.login(EMAIL_ADDRESS, EMAIL_PASSWORD)
            server.send_message(msg)
            print(f"Email sent for UID {uid}.")
        return True
    except Exception as e:
        print(f"Failed to send email: {e}")
        return False


def check_due_dates():
    sent_notifications = load_sent_notifications()
    new_notifications = set()

    try:
        wb = openpyxl.load_workbook(EXCEL_FILE)
        ws = wb.active
        today = datetime.now().date()
        uid_data = defaultdict(list)

        for row in ws.iter_rows(min_row=2, values_only=False):
            uid = str(row[1].value).strip()
            trolley_name = str(row[3].value).strip().lower()
            due_date_cell = row[8].value

            if due_date_cell:
                try:
                    # Normalize due_date
                    if isinstance(due_date_cell, str):
                        due_date = datetime.strptime(due_date_cell, '%Y-%m-%d').date()
                    else:
                        due_date = due_date_cell.date()

                    days_left = (due_date - today).days
                    notification_key = f"{uid}_{due_date.strftime('%Y-%m-%d')}"

                    if days_left in (3, 7) and notification_key not in sent_notifications:
                        uid_data[uid].append((trolley_name, days_left))
                        new_notifications.add(notification_key)
                        print(f"Added to queue: {notification_key}")

                except Exception as e:
                    print(f"Error in row: {e}")

        # Send emails and track successful notifications
        successful_notifications = set()
        for uid, items in uid_data.items():
            if items and send_email(uid, items):
                print(f"Email sent for UID: {uid}")
                # Only mark as sent if email was successful
                for item in items:
                    _, days_left = item
                    due_date = (today + timedelta(days=days_left)).strftime('%Y-%m-%d')
                    successful_notifications.add(f"{uid}_{due_date}")

        # Update sent notifications
        sent_notifications.update(successful_notifications)
        save_sent_notifications(sent_notifications)

    except Exception as e:
        print(f"Error in check_due_dates: {e}")
    finally:
        # Make sure we save any new notifications even if there's an error
        if new_notifications:
            sent_notifications.update(new_notifications)
            save_sent_notifications(sent_notifications)


# Run the check once (you can call this periodically instead of looping)
check_due_dates()  # 24 hours



@app.route('/dashboard', methods=['GET'])
def show_dashboard():
    try:
        df = pd.read_excel('rfid_log.xlsx')

        # Check required columns
        required_columns = {'Previous Completed Date', 'UID', 'Due Date', 'Trolley Name'}
        if not required_columns.issubset(df.columns):
            return f"Error: Required columns not found in the Excel file. Missing: {required_columns - set(df.columns)}"

        # Convert dates
        df['Previous Completed Date'] = pd.to_datetime(df['Previous Completed Date'])
        df['Due Date'] = pd.to_datetime(df['Due Date'])

        # Extract trolley type by removing numbers from trolley name
        df['Trolley Type'] = df['Trolley Name'].str.replace(r'\d+', '', regex=True).str.strip()

        # === Monthly Unique UID Count (Actual) ===
        df['Month_Year'] = df['Previous Completed Date'].dt.to_period('M').astype(str)
        monthly_actual = df.groupby(['Month_Year', 'Trolley Type'])['UID'].nunique().reset_index(name='Actual')

        # === Monthly Unique UID Count (Plan) ===
        df['Plan_Month_Year'] = df['Due Date'].dt.to_period('M').astype(str)
        monthly_plan = df.groupby(['Plan_Month_Year', 'Trolley Type'])['UID'].nunique().reset_index(name='Plan')

        # Merge Plan & Actual on Month-Year and Trolley Type
        monthly_data = pd.merge(
            monthly_plan,
            monthly_actual,
            how='outer',
            left_on=['Plan_Month_Year', 'Trolley Type'],
            right_on=['Month_Year', 'Trolley Type'],
            suffixes=('', '_y')
        )

        # Clean up merged columns
        monthly_data['Month_Year'] = monthly_data['Plan_Month_Year'].combine_first(monthly_data['Month_Year'])

        # Drop any duplicate columns from merge
        monthly_data = monthly_data.loc[:, ~monthly_data.columns.duplicated()]

        # Convert Month_Year to datetime
        monthly_data['Month_Date'] = pd.to_datetime(monthly_data['Month_Year'], format='%Y-%m')

        # Create readable Month-Year label like "January 2025"
        monthly_data['Month'] = monthly_data['Month_Date'].dt.strftime('%B %Y')
        monthly_data['Month_Num'] = monthly_data['Month_Date'].dt.month
        monthly_data['Year'] = monthly_data['Month_Date'].dt.year

        # Clean and sort
        monthly_data = monthly_data[['Month', 'Trolley Type', 'Plan', 'Actual', 'Month_Num', 'Year']].fillna(0)
        monthly_data = monthly_data.sort_values(['Year', 'Month_Num'])

        # Create separate chart data for each trolley type
        trolley_types = monthly_data['Trolley Type'].unique()
        trolley_charts = {}

        for trolley in trolley_types:
            trolley_data = monthly_data[monthly_data['Trolley Type'] == trolley]
            trolley_charts[trolley] = {
                'labels': trolley_data['Month'].tolist(),
                'plan': trolley_data['Plan'].astype(int).tolist(),
                'actual': trolley_data['Actual'].astype(int).tolist()
            }

        # Weekly UID data for table
        # Actual
        df['Actual_Month'] = df['Previous Completed Date'].dt.strftime('%b')
        df['Actual_Week'] = df['Actual_Month'] + ' - Week ' + (
                (df['Previous Completed Date'].dt.day - 1) // 7 + 1).astype(str)
        weekly_actual = df.groupby('Actual_Week')['UID'].nunique().reset_index(name='Actual')

        # Plan
        df['Plan_Month'] = df['Due Date'].dt.strftime('%b')
        df['Plan_Week'] = df['Plan_Month'] + ' - Week ' + ((df['Due Date'].dt.day - 1) // 7 + 1).astype(str)
        weekly_plan = df.groupby('Plan_Week')['UID'].nunique().reset_index(name='Plan')

        # Merge Plan and Actual by week label
        weekly_data = pd.merge(weekly_plan, weekly_actual, left_on='Plan_Week', right_on='Actual_Week', how='outer')

        # Choose combined week label
        weekly_data['Week_Label'] = weekly_data['Plan_Week'].combine_first(weekly_data['Actual_Week'])

        # Fill NaN with 0
        weekly_data = weekly_data[['Week_Label', 'Plan', 'Actual']].fillna(0)

        # Sort by month and week number
        weekly_data['Month_Order'] = pd.to_datetime(weekly_data['Week_Label'].str.extract(r'^(.*?) -')[0],
                                                    format='%b').dt.month
        weekly_data['Week_Number'] = weekly_data['Week_Label'].str.extract(r'Week (\d+)').astype(int)
        weekly_data = weekly_data.sort_values(by=['Month_Order', 'Week_Number'])

        return render_template('dashboard.html',
                               trolley_charts=trolley_charts,
                               weekly_data=weekly_data.to_dict(orient='records'))

    except Exception as e:
        return f"An error occurred: {str(e)}"


@app.route('/get_username/<rfid>', methods=['GET'])
def get_username(rfid):
    user_name = USER_RFID_MAPPING.get(rfid, rfid)
    return jsonify({'user_name': user_name})



if __name__ == '__main__':
    create_excel_file()
    threading.Thread(target=start_socket_server, daemon=True).start()
    threading.Thread(target=check_due_dates, daemon=True).start()
    app.run(host="0.0.0.0", port=5000, debug=True)



