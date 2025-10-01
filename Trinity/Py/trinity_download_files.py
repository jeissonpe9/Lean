import win32com.client as win32
import os
import datetime 

destination_folder = r"C:\Users\JeissonPeñaChaves\OneDrive - Lean Solutions Group\Prod\Python\Transitory_Folder\Trinity"
VALID_EXTENSIONS = ['.xlsx', '.csv']
subject_filter = "Trinity Daily Report for Lean Staffing Solutions"

# Connect to Outlook and access the specific mailbox and folder
try:
    outlook = win32.Dispatch("Outlook.Application").GetNamespace("MAPI")
    mailbox = outlook.Folders["jpenac@leangroup.com"]
    clients_folder = mailbox.Folders["Clients assigned"]
    trinity_folder = clients_folder.Folders["Trinity"]
    messages = trinity_folder.Items
    messages.Sort("[ReceivedTime]", True)  # Sort messages by received time (descending)
except Exception as e:
    print(f"Error connecting to Outlook: {e}")
    exit()

def send_alert_email(to_address, subject, body):
    """
    Envía un correo de alerta usando Outlook.
    """
    outlook = win32.Dispatch("Outlook.Application")
    mail = outlook.CreateItem(0)  # 0 = MailItem
    mail.To = to_address
    mail.Subject = subject
    mail.Body = body
    mail.Send()
    print(f"📧 Alerta enviada a {to_address}")


def save_attachments_from_folder(
    folder, 
    SAVE_FOLDER=destination_folder, 
    VALID_EXTENSIONS=VALID_EXTENSIONS, 
    today_date=None, 
    alert_email=None
):
    messages = folder.Items
    messages.Sort("[ReceivedTime]", True)
    count = 0
    mails_processed = 0

    if messages.Count == 0:
        print("⚠️ No se encontraron correos en la carpeta.")
        return

    for mail in messages:
        if mail.Class != 43:  # asegurarse que es MailItem
            continue

        mail_date = mail.ReceivedTime.date()

        # Solo procesar los de la fecha indicada
        if today_date is not None and mail_date != today_date:
            continue

        if subject_filter not in mail.Subject:
            continue

        mails_processed += 1
        print(f"📩 Procesando correo del {mail_date}: {mail.Subject}")

        attachments = mail.Attachments
        for att in attachments:
            att_name = att.FileName
            _, ext = os.path.splitext(att_name)

            if "Time_And_Attendance" not in att_name:
                continue
 
            if ext.lower() in VALID_EXTENSIONS:
                save_path = os.path.join(SAVE_FOLDER, att_name)

                base, ext = os.path.splitext(save_path)
                i = 1
                while os.path.exists(save_path):
                    save_path = f"{base}_{i}{ext}"
                    i += 1

                att.SaveAsFile(save_path)
                print(f"📎 Saved: {save_path}")
                count += 1

    if mails_processed == 0:
        msg = f"⚠️ No se encontraron correos con fecha {today_date} y asunto '{subject_filter}'."
        print(msg)
        if alert_email:
            send_alert_email(alert_email, "Alerta: correos no encontrados", msg)

    print(f"\n✅ Total attachments saved: {count}")


# Ejemplo de uso: buscar correo de HOY
today_date = datetime.date.today()

save_attachments_from_folder(
    trinity_folder,
    today_date=today_date,
    alert_email=mailbox  # <--- cámbialo por el tuyo
)