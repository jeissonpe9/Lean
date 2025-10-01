import re
import pandas as pd
from io import BytesIO
import win32com.client
from openpyxl import load_workbook
import os

# Initialize empty DataFrames to store extracted data
activity = pd.DataFrame()
processor_detail = pd.DataFrame()
processor_data = pd.DataFrame()
indexer_detail = pd.DataFrame()
indexer_data = pd.DataFrame()

# Connect to Outlook and access the specific mailbox and folder
try:
    outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
    mailbox = outlook.Folders["jpenac@leangroup.com"]
    clients_folder = mailbox.Folders["Clients assigned"]
    fitzmark_folder = clients_folder.Folders["Fitzmark"]
    messages = fitzmark_folder.Items
    messages.Sort("[ReceivedTime]", True)  # Sort messages by received time (descending)
except Exception as e:
    print(f"Error connecting to Outlook: {e}")
    exit()

# Process each email and extract attachments based on subject and file type
for mensaje in messages:
    try:
        asunto = mensaje.Subject.lower()

        for adjunto in mensaje.Attachments:
            nombre_archivo = adjunto.FileName.lower()

            # Read the attachment content into memory
            contenido = BytesIO(adjunto.PropertyAccessor.GetProperty(
                "http://schemas.microsoft.com/mapi/proptag/0x37010102"
            ))
            contenido.seek(0)

            # Process CSV files
            if nombre_archivo.endswith(".csv"):
                df_temp = pd.read_csv(contenido)
                if "activity" in asunto:
                    activity = df_temp

            # Process Excel files
            elif nombre_archivo.endswith(".xlsx"):
                if "processor" in asunto:
                    processor_detail = pd.read_excel(contenido, sheet_name="Detail", engine="openpyxl")
                    contenido.seek(0)
                    processor_data = pd.read_excel(contenido, sheet_name="Data", engine="openpyxl")

                elif "indexer" in asunto:
                    indexer_detail = pd.read_excel(contenido, sheet_name="Detail", engine="openpyxl")
                    contenido.seek(0)
                    indexer_data = pd.read_excel(contenido, sheet_name="Data", engine="openpyxl")

                    # Extract date from email subject and add it to the DataFrame
                    match = re.search(r"\d{4}-\d{2}-\d{2}", mensaje.Subject)
                    if match:
                        fecha = match.group(0)
                        indexer_data["DATE"] = fecha
                        columnas = ["DATE"] + [col for col in indexer_data.columns if col != "DATE"]
                        indexer_data = indexer_data[columnas]

    except Exception as e:
        print(f"Error processing message: {mensaje.Subject} - {e}")

# Normalize column names: uppercase and replace spaces with underscores
def normalize_columns(df):
    if not df.empty:
        df.columns = df.columns.str.upper().str.replace(" ", "_")
    return df

# Apply normalization to all DataFrames
activity = normalize_columns(activity)
processor_detail = normalize_columns(processor_detail)
processor_data = normalize_columns(processor_data)
indexer_detail = normalize_columns(indexer_detail)
indexer_data = normalize_columns(indexer_data)

# Remove unnecessary column from activity DataFrame
if not activity.empty:
    activity.drop(columns=["PAGE_COUNT"], inplace=True, errors="ignore")

# Define file paths for saving the data
base_path = r"C:\Users\JeissonPeñaChaves\Documents\LMS"
paths = {
    "Indexer_Data": (indexer_data, os.path.join(base_path, "INDEXER_DATA.xlsx")),
    "Indexer_Detail": (indexer_detail, os.path.join(base_path, "INDEXER_DETAIL.xlsx")),
    "Processor_Data": (processor_data, os.path.join(base_path, "PROCESSOR_DATA.xlsx")),
    "Processor_Detail": (processor_detail, os.path.join(base_path, "PROCESSOR_DETAIL.xlsx")),
    "Activity": (activity, os.path.join(base_path, "ACTIVITY.xlsx")),
}

# Send alert email if saving fails, attaching the failed DataFrame
def send_alert_email(df, nombre_df, error_msg):
    try:
        # Save the DataFrame to a temporary file
        temp_path = os.path.join(os.environ["TEMP"], f"{nombre_df}_error.xlsx")
        df.to_excel(temp_path, index=False)

        # Create and configure the email
        outlook = win32com.client.Dispatch("Outlook.Application")
        mail = outlook.CreateItem(0)
        mail.To = "jpenac@leangroup.com"
        mail.Subject = f"ALERT: Error saving {nombre_df}"
        mail.Body = f"An error occurred while trying to save the DataFrame '{nombre_df}'.\n\nError:\n{error_msg}\n\nThe data file is attached."

        # Attach the file and send the email
        mail.Attachments.Add(temp_path)
        mail.Send()
        print(f"Alert email sent for error in {nombre_df}")
    except Exception as e:
        print(f"Error sending alert email: {e}")

# Save DataFrame to Excel and handle errors
def save_to_excel(df, ruta_archivo, hoja):
    if df.empty:
        print(f"No data to save in sheet {hoja}.")
        return

    try:
        # Load or create the Excel workbook
        try:
            libro = load_workbook(ruta_archivo)
        except FileNotFoundError:
            from openpyxl import Workbook
            libro = Workbook()
            libro.save(ruta_archivo)
            libro = load_workbook(ruta_archivo)

        # Create sheet if it doesn't exist
        if hoja not in libro.sheetnames:
            libro.create_sheet(hoja)

        ws = libro[hoja]
        fila_inicio = ws.max_row + 1 if ws.max_row > 1 else 1

        # Write DataFrame rows to the sheet
        for r_idx, row in enumerate(df.to_numpy(), start=fila_inicio):
            for c_idx, value in enumerate(row, start=1):
                ws.cell(row=r_idx, column=c_idx, value=value)

        libro.save(ruta_archivo)
        print(f"Data from {hoja} added starting at row {fila_inicio} in {ruta_archivo}")

    except Exception as e:
        print(f"Error saving {hoja}: {e}")
        send_alert_email(df, hoja, str(e))

# Save all DataFrames to their respective Excel files
for hoja, (df, ruta) in paths.items():
    save_to_excel(df, ruta, hoja)

# Delete all emails from the folder after processing
try:
    for i in range(messages.Count, 0, -1):
        messages.Item(i).Delete()
    print("Emails deleted successfully.")
except Exception as e:
    print(f"Error deleting emails: {e}")