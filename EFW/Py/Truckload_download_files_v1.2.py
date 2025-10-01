import os
import time
import datetime
import win32com.client as win32

destination_folder = r"C:\Users\JeissonPeñaChaves\Documents\Python\_TEST"
VALID_EXTENSIONS = ['.xlsx', '.xls']
subject_filter = "Previous Day TruckLoad Shipment Count Report"
email = "jpenac@leangroup.com"
folder_1 = "Clients assigned"
folder_2 = "EFW"

# Conexión a Outlook
try:
    outlook = win32.Dispatch("Outlook.Application").GetNamespace("MAPI")
    mailbox = outlook.Folders[email]
    clients_folder = mailbox.Folders[folder_1]
    efw_folder = clients_folder.Folders[folder_2]
except Exception as e:
    print(f"Error conectando a Outlook: {e}")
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
    Revisa el último correo de la carpeta y guarda los adjuntos si cumple las condiciones.
    """
    messages = folder.Items
    messages.Sort("[ReceivedTime]", True)

    if messages.Count > 0:
        mail = messages.GetFirst()
        
        if mail.Class == 43:  # Es un MailItem
            mail_date = mail.ReceivedTime.date()

            if today_date is not None:
                if mail_date != today_date:
                    msg = f"⚠️ No hay correo de la fecha {today_date}. El más reciente es de {mail_date}."
                    print(msg)
                    if alert_email:
                        send_alert_email(alert_email, "Alerta: correo no encontrado", msg)
                    return False  # ❌ No se encontró correo de hoy
                else:
                    print(f"📩 Se encontró un correo del día {mail_date}, revisando adjuntos...")

            if subject_filter not in mail.Subject:
                print("⚠️ El último correo no coincide con el filtro de asunto.")
                return False

            # Guardar adjuntos
            count = 0
            attachments = mail.Attachments
            for att in attachments:
                att_name = att.FileName
                _, ext = os.path.splitext(att_name)

                if ext.lower() in VALID_EXTENSIONS:
                    save_path = os.path.join(SAVE_FOLDER, att_name)

                    # Evitar sobrescribir archivos
                    base, ext = os.path.splitext(save_path)
                    i = 1
                    while os.path.exists(save_path):
                        save_path = f"{base}_{i}{ext}"
                        i += 1

                    att.SaveAsFile(save_path)
                    print(f"📎 Guardado: {save_path}")
                    count += 1

            print(f"\n✅ Total adjuntos guardados: {count}")
            return True  # ✔️ Ya encontró y procesó el correo

    return False


# 🔁 Bucle que revisa cada 1 minuto hasta encontrar correo de HOY
today_date = datetime.date.today()
print(f"🔍 Buscando correo del día {today_date}...")

while True:
    encontrado = save_attachments_from_folder(
        efw_folder,
        today_date=today_date,
        alert_email=email 
    )

    if encontrado:
        print("🚀 Proceso completado, saliendo del bucle.")
        break  # Sale cuando encuentra el correo y guarda el adjunto

    print("⏳ Reintentando en 1 minuto...")
    time.sleep(60)  # Esperar 1 minuto
