import os
import ctypes
import smtplib
import requests
import pygsheets
import pandas as pd
import numpy as np
import openpyxl
from datetime import datetime, timedelta
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from email import encoders
from email.mime.base import MIMEBase
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart

def log_status(step_num, total_steps, message):
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    print(f"[{timestamp}] [STEP {step_num}/{total_steps}] 🚀 {message}")

def run_pipeline():
    # ----------------------------------------------------
    # MUTEX CHECK DISABLED BELOW
    # ----------------------------------------------------
    mutex = ctypes.windll.kernel32.CreateMutexW(None, False, "D0_Pipeline_Mutex")
    if ctypes.windll.kernel32.GetLastError() == 183:
        print("⚠️ Another instance already running. Exiting.")
        return

    TOTAL_STEPS = 9

    now = datetime.now()
    if now.hour < 14 or now.hour >= 20:
        print("="*70)
        print(f"🛑 RUN BLOCKED: Current time ({now.strftime('%H:%M')}) falls outside operations.")
        print("="*70)
        return

    print("="*70)
    print("      INITIALIZING D0 LOAD RELIABILITY AUTOMATION SYSTEM      ")
    print("="*70)

    SMTP_SERVER = "smtp.gmail.com"
    SMTP_PORT = 587
    SENDER_EMAIL = "mohammadali1.vc@flipkart.com"
    APP_PASSWORD = "xktz kgjs emxd dfdr"
    RECIPIENTS = [
        "mohammadali1.vc@flipkart.com",
        "tharun.mp@flipkart.com",
        "hemanth.s@flipkart.com",
        "khajahussain.vc@flipkart.com",
        "satabdi.ain@flipkart.com",
        "bibi.ayusha@flipkart.com",
        "pritam.biswas1@flipkart.com",
        "rakhi.kumari@flipkart.com",
        "kinchit.shah@flipkart.com",
        "vipin.sharma2@flipkart.com",
        "mihika.m@flipkart.com",
        "venkateshvinok.vc@flipkart.com",
        "abhiram@flipkart.com",
        "sukanta.sarkar@flipkart.com",
        "ashish.l@flipkart.com",
        "vishal.s1@flipkart.com",
        "devendersingh.c@flipkart.com",
        "anunay.m@flipkart.com",
        "indrajit.mondal@flipkart.com",
        # "shubham.mukherjee@flipkart.com",
        "amrita.nayak@flipkart.com",
        "aniketj1.vc@flipkart.com",
        "rini.kumari@flipkart.com",
        "arisettys.vc@flipkart.com",
        "vishal.sharma@flipkart.com",
        "manima.baishya@flipkart.com",
        "mahashweta.b@flipkart.com",
        "sheel.sinha@flipkart.com",
        "rohit.grover@flipkart.com",
        "dey.abhishek@flipkart.com",
        "abhishek.rathore2@flipkart.com"
    ]

    RECIPIENT_STRING = ", ".join(RECIPIENTS)

    # ----------------------------------------------------
    # STEP 1: ENVIRONMENT SETUP
    # ----------------------------------------------------
    log_status(1, TOTAL_STEPS, "Configuring workspace directory paths...")
    working_dir = r"C:\Users\mohammadali1.vc\Desktop\My Automation\D0 Load Reliability Report"
    if not os.path.exists(working_dir):
        os.makedirs(working_dir)
    os.chdir(working_dir)
    print(f"   Active Working Directory: {os.getcwd()}")

    # ----------------------------------------------------
    # STEP 2: GOOGLE SHEETS API (FETCH SINGLE FILE LINK)
    # ----------------------------------------------------
    log_status(2, TOTAL_STEPS, "Connecting to Google Sheets via API to grab latest log...")
    
    # Target Google Sheet ID
    single_sheet_id = '1cLLD_iDd2hGU82n4Or1kiB4sPOi3wQvL0O1jjIa-T0g'
    download_link = None
    data_updated_till = "N/A"

    try:
        gc = pygsheets.authorize(service_file='fmcentralgmailread-c9d5616c99a2.json')
        sh = gc.open_by_key(single_sheet_id)
        wks = sh[0]
        df_log = wks.get_as_df()
        
        # Clean empty log rows
        df_log = df_log.dropna(subset=['Time', 'Link'])
        
        if df_log.empty:
            print("   ❌ Google Sheet is empty or contains no valid links.")
            return

        # Extract latest row details
        latest_row = df_log.iloc[-1]
        download_link = str(latest_row['Link']).strip()
        raw_ts = latest_row['Time']
        
        print(f"   Link retrieved successfully -> {download_link[:60]}...")
        
        try:
            parsed_ts = pd.to_datetime(raw_ts)
            data_updated_till = parsed_ts.strftime('%d-%m-%Y %H:%M')
            print(f"   📊 Google Sheet Log Timestamp: {data_updated_till}")
        except Exception:
            data_updated_till = datetime.now().strftime('%d-%m-%Y %H:%M')

    except Exception as e:
        print(f"   ❌ Critical failure retrieving Google Sheet data: {e}")
        return

    # --- DEDUP GUARD: skip if this data timestamp was already sent ---
    data_hour = data_updated_till[:13]
    sent_flag = os.path.join(working_dir, f"sent_{data_hour.replace(':', '').replace('-', '').replace(' ', '_')}.flag")
    if os.path.exists(sent_flag):
        print(f"⚠️ Already sent for hour {data_hour}. Skipping.")
        return

    # --- TIME GAP GUARD: minimum 55 minutes between emails ---
    last_sent_file = os.path.join(working_dir, "last_sent_time.txt")
    if os.path.exists(last_sent_file):
        with open(last_sent_file, 'r') as f:
            last_sent = datetime.strptime(f.read().strip(), '%Y-%m-%d %H:%M:%S')
        minutes_since = (datetime.now() - last_sent).total_seconds() / 60
        if minutes_since < 55:
            print(f"⚠️ Last email sent {minutes_since:.0f} mins ago. Minimum 55 mins required. Skipping.")
            return
        else:
            print(f"   ✅ Time gap OK: {minutes_since:.0f} mins since last email. Proceeding.")

    # ----------------------------------------------------
    # STEP 3: DOWNLOAD SINGLE SOURCE CSV DATA
    # ----------------------------------------------------
    log_status(3, TOTAL_STEPS, "Downloading single source CSV file...")
    csv_filename = "DO_Report.csv"

    try:
        r = requests.get(download_link)
        if r.status_code == 200:
            with open(csv_filename, 'wb') as f:
                f.write(r.content)
            print("   Done Downloading DO_Report.csv")
        else:
            print(f"   ❌ Failed download with HTTP status: {r.status_code}")
            return

        df_master = pd.read_csv(csv_filename, low_memory=False)
        df_master.columns = [col.lower().strip() for col in df_master.columns]
        print(f"   Master Data File loaded. Total rows: {len(df_master):,}")

    except Exception as e:
        print(f"   ❌ Failed downloading or reading CSV data: {e}")
        return

    # ----------------------------------------------------
    # STEP 4: DATA CLEANING & TRANSFORMATION
    # ----------------------------------------------------
    log_status(4, TOTAL_STEPS, "Running multi-layer data cleaning filters...")
    if 'pr_zone_type' in df_master.columns:
        df_master = df_master[df_master['pr_zone_type'].astype(str).str.lower().str.strip() == 'unbagged'].copy()
        print(f"   Filtered 'unbagged' records: {len(df_master):,}")

    df_master.to_csv("Full_Unbagged_Data.csv", index=False)

    df = df_master[~df_master['pr_tracking_id'].astype(str).str.startswith(('FMP', 'MLA', '0', '1', '2', '3', '4', '5', '6', '7', '8', '9'))].copy()
    print(f"   Filtered Tracking IDs remaining: {len(df):,}")

    date_cols = [
        'pr_created_at', 'pr_mp_pickup_promise_date', 'prh_mp_first_out_for_pickup_datetime',
        'prh_mp_last_out_for_pickup_datetime', 'prh_mp_received_at_origin_datetime',
        'prh_mp_received_at_ph_datetime', 'prh_mp_received_at_seller_datetime',
        'prh_mp_dispatched_to_tc_datetime', 'prh_mp_received_at_tc_datetime',
        'ingested_at', 'rtd_cutoff'
    ]

    def clean_dates(val):
        if pd.isna(val) or str(val).strip() == "":
            return None
        try:
            parsed_dt = pd.to_datetime(val)
            if parsed_dt.year == 1970:
                return None
            return parsed_dt.strftime('%d-%m-%Y %H:%M')
        except Exception:
            return val

    for col in date_cols:
        if col in df.columns:
            df[col] = df[col].apply(clean_dates)

    today_midnight = pd.Timestamp.now().normalize()
    cutoff_date = today_midnight - pd.Timedelta(days=10)
    df['temp_created_at'] = pd.to_datetime(df['pr_created_at'], dayfirst=True, errors='coerce')
    df = df[df['temp_created_at'] >= cutoff_date].copy()
    df = df.drop(columns=['temp_created_at'])
    print(f"   Rolling 10-day dataset rows: {len(df):,}")

    mapper_file = 'Facility_Mapper.csv'
    if os.path.exists(mapper_file):
        mapper_df = pd.read_csv(mapper_file)
        df = pd.merge(df, mapper_df[['facility_id', 'Zone', 'state', 'facility_name']], left_on='pr_fulfillment_facility_id', right_on='facility_id', how='left')
        if 'facility_id' in df.columns:
            df = df.drop(columns=['facility_id'])
        print("   Zone and Hub contexts attached.")
    else:
        print(f"   ⚠️ '{mapper_file}' missing. Skipping mapping.")

    if 'pr_status' in df.columns:
        df.loc[df['pr_status'].isin(['received_at_seller', 'dispatched_to_ph', 'dispatched_to_mh']), 'pr_status'] = 'picked'
        df = df[df['pr_status'].astype(str).str.lower() != 'cancelled'].copy()

    df.to_csv('FM cut.csv', index=False)

    # ----------------------------------------------------
    # STEP 5: CALCULATE SUMMARY PIVOT GRIDS
    # ----------------------------------------------------
    log_status(5, TOTAL_STEPS, "Generating summary pivot matrix sets...")
    df['temp_dt'] = pd.to_datetime(df['pr_created_at'], dayfirst=True, errors='coerce')
    today_date = datetime.now().date()

    df_latest_day = df[df['temp_dt'].dt.date == today_date].copy()
    if df_latest_day.empty and not df.empty:
        actual_max = df['temp_dt'].max().date()
        df_latest_day = df[df['temp_dt'].dt.date == actual_max].copy()

    D0_Load = pd.pivot_table(df_latest_day, index='Zone', columns='pr_status', values='pr_tracking_id', aggfunc='count', fill_value=0, margins=True, margins_name='Grand Total')

    df_picked = df[df['pr_status'] == 'picked']
    Total_Picked_Past_and_Present = df_picked.groupby('Zone')['pr_tracking_id'].count().to_frame().T
    Total_Picked_Past_and_Present['Grand Total'] = Total_Picked_Past_and_Present.sum(axis=1)
    Total_Picked_Past_and_Present.index = ['Picked']

    statuses_to_keep = ['created', 'out_for_pickup', 'pickup_reattempt']
    df_pendency = df[df['pr_status'].isin(statuses_to_keep)].copy()
    Past_and_Present_pendency = pd.pivot_table(df_pendency, index='Zone', columns='pr_status', values='pr_tracking_id', aggfunc='count', fill_value=0, margins=True, margins_name='Grand Total')

    High_Created_Hubs = pd.pivot_table(df_pendency, index='facility_name', columns='pr_status', values='pr_tracking_id', aggfunc='count', fill_value=0)
    cols_p4 = [c for c in statuses_to_keep if c in High_Created_Hubs.columns]
    High_Created_Hubs = High_Created_Hubs.reindex(columns=cols_p4)
    High_Created_Hubs = High_Created_Hubs.sort_values(by='created', ascending=False).head(20)
    High_Created_Hubs.loc['Grand Total'] = High_Created_Hubs.sum(numeric_only=True)
    High_Created_Hubs['Grand Total'] = High_Created_Hubs.sum(axis=1, numeric_only=True)

    df_ofp = df[df['pr_status'] == 'out_for_pickup']
    High_OFP_Hubs = pd.pivot_table(df_ofp, index='facility_name', columns='pr_status', values='pr_tracking_id', aggfunc='count', fill_value=0)
    High_OFP_Hubs = High_OFP_Hubs.sort_values(by='out_for_pickup', ascending=False).head(15)
    High_OFP_Hubs.loc['Grand Total'] = High_OFP_Hubs.sum(numeric_only=True)
    High_OFP_Hubs['Grand Total'] = High_OFP_Hubs.sum(axis=1, numeric_only=True)

    print("   All 5 summary tables constructed.")

    # ----------------------------------------------------
    # STEP 6: GENERATE FORMATTED EXCEL WORKBOOK
    # ----------------------------------------------------
    log_status(6, TOTAL_STEPS, "Building styled Excel workbook...")
    excel_out_name = "Final_Summary.xlsx"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Summary Dashboard"
    ws.views.sheetView[0].showGridLines = True

    font_title = Font(name="Aptos Narrow", size=11, bold=True, color="000000")
    font_header = Font(name="Aptos Narrow", size=11, bold=True, color="000000")
    font_data = Font(name="Aptos Narrow", size=11, color="000000")
    font_total = Font(name="Aptos Narrow", size=11, bold=True, color="000000")
    fill_header = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")
    fill_total = PatternFill(start_color="B8CCE4", end_color="B8CCE4", fill_type="solid")
    thin_border = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"), top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
    border_total = Border(top=Side(border_style="thin", color="000000"), bottom=Side(border_style="double", color="000000"))

    def write_table_to_excel(ws, df_tbl, start_row, title):
        ws.cell(row=start_row, column=1, value=title).font = font_title
        header_row = start_row + 1
        headers = [df_tbl.index.name if df_tbl.index.name else "Row Labels"] + list(df_tbl.columns)
        for col_idx, text in enumerate(headers, start=1):
            cell = ws.cell(row=header_row, column=col_idx, value=text)
            cell.font = font_header; cell.fill = fill_header; cell.border = thin_border
            cell.alignment = Alignment(horizontal="left" if col_idx == 1 else "right")
        current_row = header_row + 1
        for idx_val, row_data in df_tbl.iterrows():
            is_grand_total_row = (str(idx_val) == 'Grand Total')
            cell_lbl = ws.cell(row=current_row, column=1, value=idx_val)
            cell_lbl.font = font_total if is_grand_total_row else font_data
            cell_lbl.fill = fill_total if is_grand_total_row else PatternFill(fill_type=None)
            cell_lbl.border = border_total if is_grand_total_row else thin_border
            cell_lbl.alignment = Alignment(horizontal="left")
            for col_idx, val in enumerate(row_data, start=2):
                cell_val = ws.cell(row=current_row, column=col_idx, value=val)
                col_name = df_tbl.columns[col_idx - 2]
                is_grand_total_col = (str(col_name) == 'Grand Total')
                if is_grand_total_row or is_grand_total_col:
                    cell_val.font = font_total; cell_val.fill = fill_total
                    cell_val.border = border_total if is_grand_total_row else thin_border
                else:
                    cell_val.font = font_data; cell_val.border = thin_border
                cell_val.alignment = Alignment(horizontal="right")
                if isinstance(val, (int, float)):
                    cell_val.number_format = '#,##0'
            current_row += 1
        return current_row + 2

    next_row = 2
    next_row = write_table_to_excel(ws, D0_Load, next_row, "D0 Load")
    next_row = write_table_to_excel(ws, Total_Picked_Past_and_Present, next_row, "Total Picked (Past and Present)")
    next_row = write_table_to_excel(ws, Past_and_Present_pendency, next_row, "Past and Present pendency")
    next_row = write_table_to_excel(ws, High_Created_Hubs, next_row, "Top 20 Hubs - High 'Created' Status (Past and Present)")
    write_table_to_excel(ws, High_OFP_Hubs, next_row, "Top 15 Hubs - High 'Out For Pickup' Status (Past and Present)")

    for col in ws.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        ws.column_dimensions[get_column_letter(col[0].column)].width = max(max_len + 4, 12)

    wb.save(excel_out_name)
    print(f"   Workbook saved: '{excel_out_name}'")

    # ----------------------------------------------------
    # STEP 7: BUILD HTML MAIL BODY
    # ----------------------------------------------------
    log_status(7, TOTAL_STEPS, "Assembling HTML email body...")

    def generate_html_table(df_tbl, title_text):
        first_col_name = "PH Name" if "Hubs" in title_text else "Zone"
        header_html = f"<tr><th>{first_col_name}</th>" + "".join(f"<th>{col}</th>" for col in df_tbl.columns) + "</tr>"
        rows_html = ""
        for index_val, row_data in df_tbl.iterrows():
            display_name = str(index_val).strip()
            if display_name == 'Count of pr_tracking_id':
                display_name = 'Shipment Count'
            is_total_row = (display_name == 'Grand Total')
            row_class = ' class="grand-total-row"' if is_total_row else ''
            rows_html += f"<tr{row_class}>"
            rows_html += f"<td style='text-align: left; font-weight: {'bold' if is_total_row else 'normal'};'>{display_name}</td>"
            for val in row_data:
                formatted_val = f"{val:,}" if isinstance(val, (int, float)) else str(val)
                rows_html += f"<td>{formatted_val}</td>"
            rows_html += "</tr>"
        return f'<div class="table-container"><div class="table-title">{title_text}</div><table><thead>{header_html}</thead><tbody>{rows_html}</tbody></table></div>'

    current_date_str = datetime.now().strftime("%d-%m-%Y")

    html_email_content = f"""
    <html>
    <head>
    <style>
        body {{ font-family: 'Calibri', 'Segoe UI', Arial, sans-serif; color: #333333; margin: 20px; }}
        .table-container {{ margin-bottom: 30px; }}
        .table-title {{ font-size: 13px; font-weight: bold; color: #004B87; margin-bottom: 8px; }}
        table {{ border-collapse: collapse; width: auto; min-width: 600px; font-size: 11px; border: 1px solid #000000; }}
        th {{ background-color: #1F4E79; color: #FFFFFF; font-weight: bold; text-align: center; padding: 6px 10px; border: 1px solid #000000; }}
        td {{ padding: 6px 10px; text-align: center; color: #000000; border: 1px solid #000000; background-color: #FFFFFF; }}
        .grand-total-row td {{ background-color: #FFC000 !important; font-weight: bold !important; color: #000000 !important; border-top: 1px solid #000000; border-bottom: 2px double #000000; }}
    </style>
    </head>
    <body>
    <p style="font-size: 13px;">Hi Team,</p>
    <p style="font-size: 13px; margin-bottom: 20px;">Please find the daily D0 Load and Picked performance summary report below.</p>
    {generate_html_table(D0_Load, "1. D0 Load - Zone Wise Summary (Current Day)")}
    {generate_html_table(Total_Picked_Past_and_Present, "2. Total Picked - Past and Present (Zone Wise)")}
    {generate_html_table(Past_and_Present_pendency, "3. Past and Present RTD pendency (All Master Shipments)")}
    {generate_html_table(High_Created_Hubs, "4. Top 20 Hubs - High 'Created' Status (Past and Present)")}
    {generate_html_table(High_OFP_Hubs, "5. Top 15 Hubs - High 'Out For Pickup' Status (Past and Present)")}
    <p style="font-size: 13px; margin-top: 30px;">Regards,<br><strong>EXT Large FM Team</strong></p>
    </body>
    </html>
    """

    # ----------------------------------------------------
    # STEP 8: PACKAGING EMAIL AND ATTACHMENTS
    # ----------------------------------------------------
    log_status(8, TOTAL_STEPS, "Staging email and attachments...")
    msg = MIMEMultipart('mixed')
    msg['From'] = SENDER_EMAIL
    msg['To'] = RECIPIENT_STRING
    only_time_str = data_updated_till.split(' ')[1] if ' ' in data_updated_till else data_updated_till
    msg['Subject'] = f"EXT FM: D0 Attempt Breach View | {current_date_str} | Data Updated Till: {only_time_str}"
    msg.attach(MIMEText(html_email_content, 'html'))

    for file_path in ["Final_Summary.xlsx", "FM cut.csv"]:
        if os.path.exists(file_path):
            try:
                with open(file_path, "rb") as attachment:
                    part = MIMEBase("application", "octet-stream")
                    part.set_payload(attachment.read())
                encoders.encode_base64(part)
                part.add_header("Content-Disposition", f"attachment; filename={os.path.basename(file_path)}")
                msg.attach(part)
                print(f"   Attached: {os.path.basename(file_path)}")
            except Exception as ae:
                print(f"   ❌ Failed attaching '{file_path}': {ae}")
        else:
            print(f"   ⚠️ Skipped: '{file_path}' not found.")

    # ----------------------------------------------------
    # STEP 9: DISPATCH VIA SMTP RELAY
    # ----------------------------------------------------
    log_status(9, TOTAL_STEPS, "Opening SMTP connection...")
    try:
        server = smtplib.SMTP(SMTP_SERVER, SMTP_PORT)
        server.starttls()
        server.login(SENDER_EMAIL, APP_PASSWORD)
        server.sendmail(SENDER_EMAIL, RECIPIENTS, msg.as_string())

        # --- Mark this data timestamp as sent ---
        with open(sent_flag, 'w') as f:
            f.write("sent")
        # --- Update last sent time ---
        with open(last_sent_file, 'w') as f:
            f.write(datetime.now().strftime('%Y-%m-%d %H:%M:%S'))

        print("\n" + "="*70)
        print("🎉 SUCCESS! PIPELINE RUN COMPLETED AND EMAIL TRANSMITTED.")
        print("="*70)
    except Exception as e:
        print(f"\n❌ SMTP failure: {e}")
    finally:
        try:
            server.quit()
        except Exception:
            pass

if __name__ == "__main__":
    run_pipeline()

# import os
# import ctypes
# import smtplib
# import requests
# import pygsheets
# import pandas as pd
# import openpyxl
# from datetime import datetime, timedelta
# from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
# from openpyxl.utils import get_column_letter
# from email import encoders
# from email.mime.base import MIMEBase
# from email.mime.text import MIMEText
# from email.mime.multipart import MIMEMultipart

# def log_status(step_num, total_steps, message):
#     timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
#     print(f"[{timestamp}] [STEP {step_num}/{total_steps}] 🚀 {message}")

# def run_pipeline():
#     mutex = ctypes.windll.kernel32.CreateMutexW(None, False, "D0_Pipeline_Mutex")
#     if ctypes.windll.kernel32.GetLastError() == 183:
#         print("⚠️ Another instance already running. Exiting.")
#         return

#     TOTAL_STEPS = 9

#     now = datetime.now()
#     if now.hour < 12 or now.hour >= 20:
#         print("="*70)
#         print(f"🛑 RUN BLOCKED: Current time ({now.strftime('%H:%M')}) falls outside operations.")
#         print("="*70)
#         return

#     print("="*70)
#     print("      INITIALIZING D0 LOAD RELIABILITY AUTOMATION SYSTEM      ")
#     print("="*70)

#     SMTP_SERVER = "smtp.gmail.com"
#     SMTP_PORT = 587
#     SENDER_EMAIL = "mohammadali1.vc@flipkart.com"
#     APP_PASSWORD = "wrxe vkic zzik nlye"
#     RECIPIENTS = [
#         "mohammadali1.vc@flipkart.com",
#         "tharun.mp@flipkart.com",
#         "hemanth.s@flipkart.com",
#         "khajahussain.vc@flipkart.com",
#         "satabdi.ain@flipkart.com",
#         "bibi.ayusha@flipkart.com",
#         "pritam.biswas1@flipkart.com",
#         "rakhi.kumari@flipkart.com",
#         "kinchit.shah@flipkart.com",
#         "vipin.sharma2@flipkart.com",
#         "mihika.m@flipkart.com",
#         "venkateshvinok.vc@flipkart.com",
#         "abhiram@flipkart.com",
#         "sukanta.sarkar@flipkart.com",
#         "ashish.l@flipkart.com",
#         "vishal.s1@flipkart.com",
#         "devendersingh.c@flipkart.com",
#         "anunay.m@flipkart.com",
#         "indrajit.mondal@flipkart.com",
#         "shubham.mukherjee@flipkart.com",
#         "amrita.nayak@flipkart.com",
#         "aniketj1.vc@flipkart.com",
#         "rini.kumari@flipkart.com",
#         "arisettys.vc@flipkart.com",
#         "vishal.sharma@flipkart.com",
#         "manima.baishya@flipkart.com",
#         "mahashweta.b@flipkart.com",
#         "sheel.sinha@flipkart.com",
#         "rohit.grover@flipkart.com",
#         "dey.abhishek@flipkart.com",
#         "abhishek.rathore2@flipkart.com"
#     ]
#     RECIPIENT_STRING = ", ".join(RECIPIENTS)

#     # ----------------------------------------------------
#     # STEP 1: ENVIRONMENT SETUP
#     # ----------------------------------------------------
#     log_status(1, TOTAL_STEPS, "Configuring workspace directory paths...")
#     working_dir = r"C:\Users\mohammadali1.vc\Desktop\My Automation\D0 Load Reliability Report"
#     if not os.path.exists(working_dir):
#         os.makedirs(working_dir)
#     os.chdir(working_dir)
#     print(f"   Active Working Directory: {os.getcwd()}")

#     # ----------------------------------------------------
#     # STEP 2: GOOGLE SHEETS API
#     # ----------------------------------------------------
#     log_status(2, TOTAL_STEPS, "Connecting to Google Sheets via API to grab latest logs...")
#     sheet_ids = [
#         '1K6W2_YNetTcLdbDUFiloQ0ONV3qfFfl8Ctpkz6hXrhk',
#         '1pA1Tiuavj8Kp6aD8KZ5oBN3hHOFGOiUAXFni293HOjY',
#         '1r21psZ1-p_ZuvX2XW9hola7w2SRiF14WiPNXhm4FUUE'
#     ]
#     download_links = []
#     sheet_timestamps = []
#     data_updated_till = "N/A"

#     try:
#         gc = pygsheets.authorize(service_file='fmcentralgmailread-c9d5616c99a2.json')
#         for i, s_id in enumerate(sheet_ids, start=1):
#             sh = gc.open_by_key(s_id)
#             wks = sh[0]
#             df_log = wks.get_as_df()
#             latest_link = df_log.iloc[-1]['Link'].strip()
#             download_links.append(latest_link)
#             print(f"   Part {i}: Link caught successfully -> {latest_link[:50]}...")
#             raw_ts = df_log.iloc[-1].iloc[0]
#             try:
#                 parsed_ts = pd.to_datetime(raw_ts)
#                 sheet_timestamps.append(parsed_ts)
#             except:
#                 pass

#         if sheet_timestamps:
#             latest_log_datetime = max(sheet_timestamps)
#             data_updated_till = latest_log_datetime.strftime('%d-%m-%Y %H:%M')
#             print(f"   📊 Max Google Sheet Log Timestamp: {data_updated_till}")

#     except Exception as e:
#         print(f"   ❌ Critical failure retrieving Google Sheet data: {e}")
#         return

#     # --- DEDUP GUARD: skip if this data timestamp was already sent ---
#     # Extract just the date + hour from data timestamp (e.g. "24-07-2026 15")
#     data_hour = data_updated_till[:13]  # "24-07-2026 15"
#     sent_flag = os.path.join(working_dir, f"sent_{data_hour.replace(':', '').replace('-', '').replace(' ', '_')}.flag")
#     if os.path.exists(sent_flag):
#         print(f"⚠️ Already sent for hour {data_hour}. Skipping.")
#         return

#     # --- TIME GAP GUARD: minimum 55 minutes between emails ---
#     last_sent_file = os.path.join(working_dir, "last_sent_time.txt")
#     if os.path.exists(last_sent_file):
#         with open(last_sent_file, 'r') as f:
#             last_sent = datetime.strptime(f.read().strip(), '%Y-%m-%d %H:%M:%S')
#         minutes_since = (datetime.now() - last_sent).total_seconds() / 60
#         if minutes_since < 55:
#             print(f"⚠️ Last email sent {minutes_since:.0f} mins ago. Minimum 55 mins required. Skipping.")
#             return
#         else:
#             print(f"   ✅ Time gap OK: {minutes_since:.0f} mins since last email. Proceeding.")

#     # ----------------------------------------------------
#     # STEP 3: DOWNLOAD & CONCATENATE RAW DATA
#     # ----------------------------------------------------
#     log_status(3, TOTAL_STEPS, "Downloading source CSV data streams...")
#     all_data = []
#     for i, link in enumerate(download_links, start=1):
#         print(f"   Downloading segment {i} of {len(download_links)}...")
#         try:
#             r = requests.get(link)
#             filename = f"DO_Part_{i}.csv"
#             with open(filename, 'wb') as f:
#                 f.write(r.content)
#             temp_df = pd.read_csv(filename, low_memory=False)
#             temp_df.columns = [col.lower().strip() for col in temp_df.columns]
#             all_data.append(temp_df)
#         except Exception as e:
#             print(f"   ❌ Failed to pull data chunk {i}: {e}")
#             return

#     df_master = pd.concat(all_data, ignore_index=True)
#     print(f"   Master Matrix loaded. Total rows: {len(df_master):,}")

#     # ----------------------------------------------------
#     # STEP 4: DATA CLEANING & TRANSFORMATION
#     # ----------------------------------------------------
#     log_status(4, TOTAL_STEPS, "Running multi-layer data cleaning filters...")
#     if 'pr_zone_type' in df_master.columns:
#         df_master = df_master[df_master['pr_zone_type'].astype(str).str.lower().str.strip() == 'unbagged'].copy()
#         print(f"   Filtered 'unbagged' records: {len(df_master):,}")

#     df_master.to_csv("Full_Unbagged_Data.csv", index=False)

#     df = df_master[~df_master['pr_tracking_id'].astype(str).str.startswith(('FMP', 'MLA', '0', '1', '2', '3', '4', '5', '6', '7', '8', '9'))].copy()
#     print(f"   Filtered Tracking IDs remaining: {len(df):,}")

#     date_cols = [
#         'pr_created_at', 'pr_mp_pickup_promise_date', 'prh_mp_first_out_for_pickup_datetime',
#         'prh_mp_last_out_for_pickup_datetime', 'prh_mp_received_at_origin_datetime',
#         'prh_mp_received_at_ph_datetime', 'prh_mp_received_at_seller_datetime',
#         'prh_mp_dispatched_to_tc_datetime', 'prh_mp_received_at_tc_datetime',
#         'ingested_at', 'rtd_cutoff'
#     ]

#     def clean_dates(val):
#         if pd.isna(val) or str(val).strip() == "":
#             return None
#         try:
#             parsed_dt = pd.to_datetime(val)
#             if parsed_dt.year == 1970:
#                 return None
#             return parsed_dt.strftime('%d-%m-%Y %H:%M')
#         except:
#             return val

#     for col in date_cols:
#         if col in df.columns:
#             df[col] = df[col].apply(clean_dates)

#     today_midnight = pd.Timestamp.now().normalize()
#     cutoff_date = today_midnight - pd.Timedelta(days=10)
#     df['temp_created_at'] = pd.to_datetime(df['pr_created_at'], dayfirst=True, errors='coerce')
#     df = df[df['temp_created_at'] >= cutoff_date].copy()
#     df = df.drop(columns=['temp_created_at'])
#     print(f"   Rolling 10-day dataset rows: {len(df):,}")

#     mapper_file = 'Facility_Mapper.csv'
#     if os.path.exists(mapper_file):
#         mapper_df = pd.read_csv(mapper_file)
#         df = pd.merge(df, mapper_df[['facility_id', 'Zone', 'state', 'facility_name']], left_on='pr_fulfillment_facility_id', right_on='facility_id', how='left')
#         if 'facility_id' in df.columns:
#             df = df.drop(columns=['facility_id'])
#         print("   Zone and Hub contexts attached.")
#     else:
#         print(f"   ⚠️ '{mapper_file}' missing. Skipping mapping.")

#     if 'pr_status' in df.columns:
#         df.loc[df['pr_status'].isin(['received_at_seller', 'dispatched_to_ph', 'dispatched_to_mh']), 'pr_status'] = 'picked'
#         df = df[df['pr_status'].astype(str).str.lower() != 'cancelled'].copy()

#     df.to_csv('FM cut.csv', index=False)

#     # ----------------------------------------------------
#     # STEP 5: CALCULATE SUMMARY PIVOT GRIDS
#     # ----------------------------------------------------
#     log_status(5, TOTAL_STEPS, "Generating summary pivot matrix sets...")
#     df['temp_dt'] = pd.to_datetime(df['pr_created_at'], dayfirst=True, errors='coerce')
#     today_date = datetime.now().date()

#     df_latest_day = df[df['temp_dt'].dt.date == today_date].copy()
#     if df_latest_day.empty:
#         actual_max = df['temp_dt'].max().date()
#         df_latest_day = df[df['temp_dt'].dt.date == actual_max].copy()

#     D0_Load = pd.pivot_table(df_latest_day, index='Zone', columns='pr_status', values='pr_tracking_id', aggfunc='count', fill_value=0, margins=True, margins_name='Grand Total')

#     df_picked = df[df['pr_status'] == 'picked']
#     Total_Picked_Past_and_Present = df_picked.groupby('Zone')['pr_tracking_id'].count().to_frame().T
#     Total_Picked_Past_and_Present['Grand Total'] = Total_Picked_Past_and_Present.sum(axis=1)
#     Total_Picked_Past_and_Present.index = ['Picked']

#     statuses_to_keep = ['created', 'out_for_pickup', 'pickup_reattempt']
#     df_pendency = df[df['pr_status'].isin(statuses_to_keep)].copy()
#     Past_and_Present_pendency = pd.pivot_table(df_pendency, index='Zone', columns='pr_status', values='pr_tracking_id', aggfunc='count', fill_value=0, margins=True, margins_name='Grand Total')

#     High_Created_Hubs = pd.pivot_table(df_pendency, index='facility_name', columns='pr_status', values='pr_tracking_id', aggfunc='count', fill_value=0)
#     cols_p4 = [c for c in statuses_to_keep if c in High_Created_Hubs.columns]
#     High_Created_Hubs = High_Created_Hubs.reindex(columns=cols_p4)
#     High_Created_Hubs = High_Created_Hubs.sort_values(by='created', ascending=False).head(20)
#     High_Created_Hubs.loc['Grand Total'] = High_Created_Hubs.sum(numeric_only=True)
#     High_Created_Hubs['Grand Total'] = High_Created_Hubs.sum(axis=1, numeric_only=True)

#     df_ofp = df[df['pr_status'] == 'out_for_pickup']
#     High_OFP_Hubs = pd.pivot_table(df_ofp, index='facility_name', columns='pr_status', values='pr_tracking_id', aggfunc='count', fill_value=0)
#     High_OFP_Hubs = High_OFP_Hubs.sort_values(by='out_for_pickup', ascending=False).head(15)
#     High_OFP_Hubs.loc['Grand Total'] = High_OFP_Hubs.sum(numeric_only=True)
#     High_OFP_Hubs['Grand Total'] = High_OFP_Hubs.sum(axis=1, numeric_only=True)

#     print("   All 5 summary tables constructed.")

#     # ----------------------------------------------------
#     # STEP 6: GENERATE FORMATTED EXCEL WORKBOOK
#     # ----------------------------------------------------
#     log_status(6, TOTAL_STEPS, "Building styled Excel workbook...")
#     excel_out_name = "Final_Summary.xlsx"
#     wb = openpyxl.Workbook()
#     ws = wb.active
#     ws.title = "Summary Dashboard"
#     ws.views.sheetView[0].showGridLines = True

#     font_title = Font(name="Aptos Narrow", size=11, bold=True, color="000000")
#     font_header = Font(name="Aptos Narrow", size=11, bold=True, color="000000")
#     font_data = Font(name="Aptos Narrow", size=11, color="000000")
#     font_total = Font(name="Aptos Narrow", size=11, bold=True, color="000000")
#     fill_header = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")
#     fill_total = PatternFill(start_color="B8CCE4", end_color="B8CCE4", fill_type="solid")
#     thin_border = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"), top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
#     border_total = Border(top=Side(border_style="thin", color="000000"), bottom=Side(border_style="double", color="000000"))

#     def write_table_to_excel(ws, df_tbl, start_row, title):
#         ws.cell(row=start_row, column=1, value=title).font = font_title
#         header_row = start_row + 1
#         headers = [df_tbl.index.name if df_tbl.index.name else "Row Labels"] + list(df_tbl.columns)
#         for col_idx, text in enumerate(headers, start=1):
#             cell = ws.cell(row=header_row, column=col_idx, value=text)
#             cell.font = font_header; cell.fill = fill_header; cell.border = thin_border
#             cell.alignment = Alignment(horizontal="left" if col_idx == 1 else "right")
#         current_row = header_row + 1
#         for idx_val, row_data in df_tbl.iterrows():
#             is_grand_total_row = (str(idx_val) == 'Grand Total')
#             cell_lbl = ws.cell(row=current_row, column=1, value=idx_val)
#             cell_lbl.font = font_total if is_grand_total_row else font_data
#             cell_lbl.fill = fill_total if is_grand_total_row else PatternFill(fill_type=None)
#             cell_lbl.border = border_total if is_grand_total_row else thin_border
#             cell_lbl.alignment = Alignment(horizontal="left")
#             for col_idx, val in enumerate(row_data, start=2):
#                 cell_val = ws.cell(row=current_row, column=col_idx, value=val)
#                 col_name = df_tbl.columns[col_idx - 2]
#                 is_grand_total_col = (str(col_name) == 'Grand Total')
#                 if is_grand_total_row or is_grand_total_col:
#                     cell_val.font = font_total; cell_val.fill = fill_total
#                     cell_val.border = border_total if is_grand_total_row else thin_border
#                 else:
#                     cell_val.font = font_data; cell_val.border = thin_border
#                 cell_val.alignment = Alignment(horizontal="right")
#                 if isinstance(val, (int, float)):
#                     cell_val.number_format = '#,##0'
#             current_row += 1
#         return current_row + 2

#     next_row = 2
#     next_row = write_table_to_excel(ws, D0_Load, next_row, "D0 Load")
#     next_row = write_table_to_excel(ws, Total_Picked_Past_and_Present, next_row, "Total Picked (Past and Present)")
#     next_row = write_table_to_excel(ws, Past_and_Present_pendency, next_row, "Past and Present pendency")
#     next_row = write_table_to_excel(ws, High_Created_Hubs, next_row, "Top 20 Hubs - High 'Created' Status (Past and Present)")
#     write_table_to_excel(ws, High_OFP_Hubs, next_row, "Top 15 Hubs - High 'Out For Pickup' Status (Past and Present)")

#     for col in ws.columns:
#         max_len = max(len(str(cell.value or '')) for cell in col)
#         ws.column_dimensions[get_column_letter(col[0].column)].width = max(max_len + 4, 12)

#     wb.save(excel_out_name)
#     print(f"   Workbook saved: '{excel_out_name}'")

#     # ----------------------------------------------------
#     # STEP 7: BUILD HTML MAIL BODY
#     # ----------------------------------------------------
#     log_status(7, TOTAL_STEPS, "Assembling HTML email body...")

#     def generate_html_table(df_tbl, title_text):
#         first_col_name = "PH Name" if "Hubs" in title_text else "Zone"
#         header_html = f"<tr><th>{first_col_name}</th>" + "".join(f"<th>{col}</th>" for col in df_tbl.columns) + "</tr>"
#         rows_html = ""
#         for index_val, row_data in df_tbl.iterrows():
#             display_name = str(index_val).strip()
#             if display_name == 'Count of pr_tracking_id':
#                 display_name = 'Shipment Count'
#             is_total_row = (display_name == 'Grand Total')
#             row_class = ' class="grand-total-row"' if is_total_row else ''
#             rows_html += f"<tr{row_class}>"
#             rows_html += f"<td style='text-align: left; font-weight: {'bold' if is_total_row else 'normal'};'>{display_name}</td>"
#             for val in row_data:
#                 formatted_val = f"{val:,}" if isinstance(val, (int, float)) else str(val)
#                 rows_html += f"<td>{formatted_val}</td>"
#             rows_html += "</tr>"
#         return f'<div class="table-container"><div class="table-title">{title_text}</div><table><thead>{header_html}</thead><tbody>{rows_html}</tbody></table></div>'

#     current_date_str = datetime.now().strftime("%d-%m-%Y")

#     html_email_content = f"""
#     <html>
#     <head>
#     <style>
#         body {{ font-family: 'Calibri', 'Segoe UI', Arial, sans-serif; color: #333333; margin: 20px; }}
#         .table-container {{ margin-bottom: 30px; }}
#         .table-title {{ font-size: 13px; font-weight: bold; color: #004B87; margin-bottom: 8px; }}
#         table {{ border-collapse: collapse; width: auto; min-width: 600px; font-size: 11px; border: 1px solid #000000; }}
#         th {{ background-color: #1F4E79; color: #FFFFFF; font-weight: bold; text-align: center; padding: 6px 10px; border: 1px solid #000000; }}
#         td {{ padding: 6px 10px; text-align: center; color: #000000; border: 1px solid #000000; background-color: #FFFFFF; }}
#         .grand-total-row td {{ background-color: #FFC000 !important; font-weight: bold !important; color: #000000 !important; border-top: 1px solid #000000; border-bottom: 2px double #000000; }}
#     </style>
#     </head>
#     <body>
#     <p style="font-size: 13px;">Hi Team,</p>
#     <p style="font-size: 13px; margin-bottom: 20px;">Please find the daily D0 Load and Picked performance summary report below.</p>
#     {generate_html_table(D0_Load, "1. D0 Load - Zone Wise Summary (Current Day)")}
#     {generate_html_table(Total_Picked_Past_and_Present, "2. Total Picked - Past and Present (Zone Wise)")}
#     {generate_html_table(Past_and_Present_pendency, "3. Past and Present RTD pendency (All Master Shipments)")}
#     {generate_html_table(High_Created_Hubs, "4. Top 20 Hubs - High 'Created' Status (Past and Present)")}
#     {generate_html_table(High_OFP_Hubs, "5. Top 15 Hubs - High 'Out For Pickup' Status (Past and Present)")}
#     <p style="font-size: 13px; margin-top: 30px;">Regards,<br><strong>EXT Large FM Team</strong></p>
#     </body>
#     </html>
#     """

#     # ----------------------------------------------------
#     # STEP 8: PACKAGING EMAIL AND ATTACHMENTS
#     # ----------------------------------------------------
#     log_status(8, TOTAL_STEPS, "Staging email and attachments...")
#     msg = MIMEMultipart('mixed')
#     msg['From'] = SENDER_EMAIL
#     msg['To'] = RECIPIENT_STRING
#     only_time_str = data_updated_till.split(' ')[1] if ' ' in data_updated_till else data_updated_till
#     msg['Subject'] = f"EXT FM: D0 Attempt Breach View | {current_date_str} | Data Updated Till: {only_time_str}"
#     msg.attach(MIMEText(html_email_content, 'html'))

#     for file_path in ["Final_Summary.xlsx", "FM cut.csv"]:
#         if os.path.exists(file_path):
#             try:
#                 with open(file_path, "rb") as attachment:
#                     part = MIMEBase("application", "octet-stream")
#                     part.set_payload(attachment.read())
#                 encoders.encode_base64(part)
#                 part.add_header("Content-Disposition", f"attachment; filename={os.path.basename(file_path)}")
#                 msg.attach(part)
#                 print(f"   Attached: {os.path.basename(file_path)}")
#             except Exception as ae:
#                 print(f"   ❌ Failed attaching '{file_path}': {ae}")
#         else:
#             print(f"   ⚠️ Skipped: '{file_path}' not found.")

#     # ----------------------------------------------------
#     # STEP 9: DISPATCH VIA SMTP RELAY
#     # ----------------------------------------------------
#     log_status(9, TOTAL_STEPS, "Opening SMTP connection...")
#     try:
#         server = smtplib.SMTP(SMTP_SERVER, SMTP_PORT)
#         server.starttls()
#         server.login(SENDER_EMAIL, APP_PASSWORD)
#         server.sendmail(SENDER_EMAIL, RECIPIENTS, msg.as_string())

#         # --- Mark this data timestamp as sent ---
#         with open(sent_flag, 'w') as f:
#             f.write("sent")
#         # --- Update last sent time ---
#         with open(last_sent_file, 'w') as f:
#             f.write(datetime.now().strftime('%Y-%m-%d %H:%M:%S'))

#         print("\n" + "="*70)
#         print("🎉 SUCCESS! PIPELINE RUN COMPLETED AND EMAIL TRANSMITTED.")
#         print("="*70)
#     except Exception as e:
#         print(f"\n❌ SMTP failure: {e}")
#     finally:
#         try:
#             server.quit()
#         except:
#             pass

# if __name__ == "__main__":
#     run_pipeline()