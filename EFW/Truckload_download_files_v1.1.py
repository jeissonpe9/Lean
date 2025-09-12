import win32com.client as win32
import os
import datetime

destination_folder = r"C:\Users\JeissonPeñaChaves\OneDrive - Lean Solutions Group\Prod\Python\Transitory_Folder\EFW\Truckload"
VALID_EXTENSIONS = ['.xlsx', '.xls']
subject_filter = "Previous Day TruckLoad Shipment Count Report"

# Connect to Outlook and access the specific mailbox and folder
try:
    outlook = win32.Dispatch("Outlook.Application").GetNamespace("MAPI")
    mailbox = outlook.Folders["jpenac@leangroup.com"]
    clients_folder = mailbox.Folders["Clients assigned"]
    fitzmark_folder = clients_folder.Folders["EFW"]
    messages = fitzmark_folder.Items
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


def save_attachments_from_folder(folder, SAVE_FOLDER=destination_folder, VALID_EXTENSIONS=VALID_EXTENSIONS, today_date=None, alert_email=None):
    """
    Save attachments only from the most recent email in the specified Outlook folder.
    Only continues if the last email's received date matches today_date.
    Si no coincide, envía una alerta por correo.
    """
    messages = folder.Items
    messages.Sort("[ReceivedTime]", True)
    count = 0

    if messages.Count > 0:
        mail = messages.GetFirst()
        
        if mail.Class == 43:  # Asegurarse de que es un MailItem
            mail_date = mail.ReceivedTime.date()

            if today_date is not None:
                if mail_date != today_date:
                    msg = f"⚠️ No hay correo de la fecha {today_date}. El más reciente es de {mail_date}."
                    print(msg)
                    
                    # Enviar alerta si se configuró
                    if alert_email:
                        send_alert_email(alert_email, "Alerta: correo no encontrado", msg)
                    return
                else:
                    print(f"📩 Se encontró un correo del día {mail_date}, procediendo con los adjuntos...")

            if subject_filter not in mail.Subject:
                print("⚠️ El último correo no coincide con el filtro de asunto.")
                return

            # Procesar adjuntos
            attachments = mail.Attachments
            for att in attachments:
                att_name = att.FileName
                _, ext = os.path.splitext(att_name)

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

    print(f"\n✅ Total attachments saved: {count}")


# Ejemplo de uso: buscar correo de HOY
today_date = datetime.date.today()

save_attachments_from_folder(
    fitzmark_folder,
    today_date=today_date,
    alert_email=mailbox  # <--- cámbialo por el tuyo
)