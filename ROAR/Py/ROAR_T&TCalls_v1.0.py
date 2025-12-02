import os
import re
import camelot
import pdfplumber
import pandas as pd
from datetime import datetime
import win32com.client as win32
from dotenv import load_dotenv

load_dotenv() # Load environment variables from .env file

path = r"C:\Users\JeissonPeñaChaves\OneDrive - Lean Solutions Group\Prod\Accounts\ROAR_LOGISTICS\Excel\Data_Source\T&T"
destination_path = r"C:\Users\JeissonPeñaChaves\OneDrive - Lean Solutions Group\Prod\Accounts\ROAR_LOGISTICS\Excel\Data_Source\T&T"
VALID_EXTENSIONS = ['.pdf']
subject_filter = "Lean T&T Daily Calls"
folder_1 = "Clients assigned"
folder_2 = "ROAR"
email = os.getenv("email_user")
alert_recipient = email 

# -----------------------------------------------------------
# Function to send email alert
# -----------------------------------------------------------
def send_alert(subject, message):
    try:
        outlook = win32.Dispatch("Outlook.Application")
        mail = outlook.CreateItem(0)
        mail.To = alert_recipient
        mail.Subject = subject
        mail.Body = message
        mail.Send()
        print(f"📨 Alert email sent to {alert_recipient}")
    except Exception as e:
        print(f"❌ ERROR sending alert email: {e}")


# -----------------------------------------------------------
# Main Process
# -----------------------------------------------------------
print("🔍 Connecting to Outlook...")

try:
    outlook = win32.Dispatch("Outlook.Application").GetNamespace("MAPI")
    mailbox = outlook.Folders[email]
    main_folder = mailbox.Folders[folder_1]
    subfolder = main_folder.Folders[folder_2]
except Exception as e:
    error_msg = f"❌ ERROR: Failed to access Outlook folders.\nDetails: {e}"
    print(error_msg)
    send_alert("T&T File Error - Cannot Access Outlook Folder", error_msg)
    raise SystemExit()


print(f"📂 Searching in folder: {folder_1} → {folder_2}")

# Retrieve and sort emails
try:
    messages = subfolder.Items
    messages.Sort("[ReceivedTime]", True)
except Exception as e:
    error_msg = f"❌ ERROR: Unable to retrieve or sort emails.\nDetails: {e}"
    print(error_msg)
    send_alert("T&T File Error - Cannot Retrieve Emails", error_msg)
    raise SystemExit()


latest_matching_email = None

# Find most recent matching email
for msg in messages:
    try:
        if subject_filter.lower() in msg.Subject.lower():
            latest_matching_email = msg
            break
    except:
        continue

# -----------------------------------------------------------
# ERROR: No email found
# -----------------------------------------------------------
if latest_matching_email is None:
    error_msg = (
        "❌ ERROR: No email found with subject filter:\n"
        f"   '{subject_filter}'\n"
        f"Folder searched: {folder_1} → {folder_2}"
    )
    print(error_msg)
    send_alert("T&T File Error - No Email Found", error_msg)
    raise SystemExit()

print(f"📧 Found email: {latest_matching_email.Subject}")
print(f"   Received: {latest_matching_email.ReceivedTime}")


# -----------------------------------------------------------
# Attempt to save PDF attachments
# -----------------------------------------------------------
attachment_saved = False

try:
    for att in latest_matching_email.Attachments:
        filename = att.FileName
        ext = os.path.splitext(filename)[1].lower()

        if ext in VALID_EXTENSIONS:
            save_path = os.path.join(destination_path, filename)
            att.SaveAsFile(save_path)
            print(f"   ✔ Saved attachment: {filename}")
            print(f"     ➜ Location: {save_path}")
            attachment_saved = True
except Exception as e:
    error_msg = (
        f"❌ ERROR saving attachment from email.\n"
        f"Email subject: {latest_matching_email.Subject}\n"
        f"Details: {e}"
    )
    print(error_msg)
    send_alert("T&T File Error - Attachment Download Failed", error_msg)
    raise SystemExit()


# -----------------------------------------------------------
# ERROR: Email exists but contains NO valid PDF attachments
# -----------------------------------------------------------
if not attachment_saved:
    error_msg = (
        f"⚠️ WARNING: Email found but contains no PDF attachments.\n"
        f"Email subject: {latest_matching_email.Subject}"
    )
    print(error_msg)
    send_alert("T&T File Error - No PDF Attachment Found", error_msg)
    raise SystemExit()


print("🎉 All PDF attachments downloaded successfully!")

def load_tt_calls(path):
    print("🔍 Starting table extraction process...")
    
    # List all PDF files in the directory
    pdf_files = [f for f in os.listdir(path) if f.lower().endswith(".pdf")]
    print(f"📄 PDFs found: {len(pdf_files)}")

    final_tables = []

    for file in pdf_files:
        file_path = os.path.join(path, file)
        print(f"\n➡️ Processing file: {file}")

        # Try extracting all tables using STREAM mode
        try:
            tables = camelot.read_pdf(file_path, pages="all", flavor="stream")
        except Exception as e:
            print(f"❌ Error reading tables from {file}: {e}")
            continue

        if len(tables) == 0:
            print(f"⚠️ No tables detected in {file}")
            continue

        print(f"   ➜ Detected tables: {len(tables)}")

        # Identify tables containing agent data
        agent_tables = []
        for t in tables:
            df = t.df

            # Criterion 1: Contains header "Agent"
            has_agent_header = df.apply(
                lambda row: row.astype(str).str.contains("Agent", case=False).any(),
                axis=1
            ).any()

            # Criterion 2: Contains agent names like: Name(#)
            has_agent_names = df.apply(
                lambda row: row.astype(str).str.contains(r"\(\d+\)", regex=True).any(),
                axis=1
            ).any()

            if has_agent_header or has_agent_names:
                agent_tables.append(df)

        if not agent_tables:
            print(f"⚠️ No agent table found in {file}")
            continue

        print(f"   ➜ Agent-related tables found: {len(agent_tables)}")

        # Select the largest valid agent table
        best_table = max(agent_tables, key=lambda x: x.shape[0])

        # First row becomes header
        best_table.columns = best_table.iloc[0]
        best_table = best_table[1:]  # Remove original header
        best_table.reset_index(drop=True, inplace=True)

        print(f"   ✔ Selected best agent table with {best_table.shape[0]} rows")

        final_tables.append(best_table)

    if not final_tables:
        print("❌ No valid tables found across all PDFs.")
        return pd.DataFrame()

    print("\n✅ Successfully extracted all agent tables.")
    return pd.concat(final_tables, ignore_index=True)



def extract_report_date(path):
    print("\n📅 Extracting date from first PDF...")

    # List PDF files
    pdf_files = [f for f in os.listdir(path) if f.lower().endswith(".pdf")]
    if not pdf_files:
        print("❌ No PDF files found in directory.")
        return None

    # Only read the first PDF (all have the same date)
    file_path = os.path.join(path, pdf_files[0])

    print(f"➡️ Reading date from: {pdf_files[0]}")

    # Open PDF and extract text from first page
    with pdfplumber.open(file_path) as pdf:
        first_page = pdf.pages[0]
        text = first_page.extract_text()

    # Pattern example: Tuesday, November 25, 2025
    date_regex = r"[A-Za-z]+,\s+[A-Za-z]+\s+\d{1,2},\s+\d{4}"
    match = re.search(date_regex, text)

    if not match:
        print("⚠️ Date not found in PDF text.")
        return None

    found_date = match.group(0)
    print(f"   ✔ Found date: {found_date}")

    parsed_date = datetime.strptime(found_date, "%A, %B %d, %Y")
    print(f"   ✔ Parsed date (YYYY-MM-DD): {parsed_date.date()}")

    return parsed_date.date()



def add_date_column(df, date_value):
    print("🧩 Adding date column to DataFrame...")
    df.insert(0, "Date", date_value)
    print("   ✔ Date column added successfully")
    return df



# ---------------- RUN MAIN PROCESS ----------------

df = load_tt_calls(path)
report_date = extract_report_date(path)
df = add_date_column(df, report_date)

# Convert all column names to uppercase
df.columns = df.columns.str.upper()

# Format date for file name
date_str = report_date.strftime('%Y%m%d')

# Output Excel path
output_excel = fr"C:\Users\JeissonPeñaChaves\OneDrive - Lean Solutions Group\Prod\Python\Transitory_Folder\ROAR\T&T\T&T_Calls_Processed_{date_str}.xlsx"

print(f"\n💾 Saving final Excel file to:\n{output_excel}")

df.to_excel(output_excel, index=False)
print("   ✔ Excel file saved successfully!")



def delete_all_files(folder_path):
    print(f"\n🗑 Deleting files inside: {folder_path}")
    for filename in os.listdir(folder_path):
        file_path = os.path.join(folder_path, filename)
        if os.path.isfile(file_path):
            os.remove(file_path)
            print(f"   ✔ Deleted: {filename}")
    print("🧹 Cleanup complete!")


# Delete PDF source files
delete_all_files(path)